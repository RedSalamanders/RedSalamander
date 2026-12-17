#include "FolderWindow.FileOperations.State.Private.h"
#include "FolderWindow.FileOperationsInternal.h"
#ifdef ENABLE_TESTS
#include "FolderWindow.FileOperations.Tests.Runner.h"
#endif
#include "FileOperationArtifactRegistry.h"
#include "FileSystemPathIdentity.h"
#include "FileSystemRouteContract.h"
#include "HostServices.h"
#include "NavigationLocation.h"
#include "PathUtils.h"

#include <limits>
#include <numeric>
#include <unordered_map>
#include <unordered_set>

namespace
{
using FileOperations::FileOperationPlan;
using FileOperations::PlanRejectionBucket;

[[nodiscard]] bool WantsOperationConfirmation(const Common::Settings::Settings* settings,
                                              FileSystemOperation operation,
                                              FolderView::FileOperationRequest::Origin origin = FolderView::FileOperationRequest::Origin::PaneCommand) noexcept
{
    if (! settings || ! settings->confirmations)
    {
        return false;
    }

    // One origin owns the optional prompt. A pasted Move does not also consume the Move preference.
    const auto& targets = settings->confirmations->confirmOn;
    using Origin        = FolderView::FileOperationRequest::Origin;
    switch (origin)
    {
        case Origin::ClipboardPaste: return targets.paste;
        case Origin::InternalDrop:
        case Origin::ExternalDrop: return targets.dragDrop;
        case Origin::PaneCommand:
            return (operation == FILESYSTEM_COPY && targets.copy) || (operation == FILESYSTEM_MOVE && targets.move) ||
                   (operation == FILESYSTEM_DELETE && targets.deleteItems);
        case Origin::MoveFolderPicker:
        case Origin::PackCleanup:
        case Origin::UnpackCleanup:
        case Origin::InlineF2: return false;
    }
    return false;
}

constexpr ULONGLONG kVerificationCapabilityUiBudgetMs = 300ull;
#ifdef ENABLE_TESTS
std::atomic<bool> g_forceVerificationCapabilityBudgetExceeded{false};
#endif

[[nodiscard]] bool IsQualifiedEndpointValid(const FileOperations::QualifiedEndpoint& endpoint) noexcept
{
    return ! endpoint.pluginId.empty() && ! endpoint.instanceId.empty() && ! endpoint.profileId.empty() && ! endpoint.rootId.empty() &&
           endpoint.pathIdentity.has_value() && endpoint.pathIdentity->pathTextStableIdentity &&
           endpoint.cancellationRouteClass != FileOperations::CancellationRouteClass::Uncontained &&
           ((endpoint.cancellationRouteClass == FileOperations::CancellationRouteClass::ProviderWatchdog && endpoint.providerWatchdogTimeoutMs != 0u) ||
            (endpoint.cancellationRouteClass == FileOperations::CancellationRouteClass::Bounded && endpoint.providerWatchdogTimeoutMs == 0u));
}

[[nodiscard]] bool IsLocalFileSystemEndpointImpl(const FileOperations::QualifiedEndpoint& endpoint) noexcept
{
    return NavigationLocation::EqualsNoCase(endpoint.pluginId, L"builtin/file-system");
}

[[nodiscard]] bool QualifiedEndpointsMatchImpl(const FileOperations::QualifiedEndpoint& left, const FileOperations::QualifiedEndpoint& right) noexcept
{
    return NavigationLocation::EqualsNoCase(left.pluginId, right.pluginId) && left.instanceId == right.instanceId && left.profileId == right.profileId &&
           left.rootId == right.rootId;
}

[[nodiscard]] bool QualifiedEndpointsShareObjectIdentityDomainImpl(const FileOperations::QualifiedEndpoint& left,
                                                                   const FileOperations::QualifiedEndpoint& right) noexcept
{
    // rootId qualifies strategy topology, not the provider's object-ID namespace. Aliases such as
    // a drive path and its UNC administrative share can have different roots while BindObject
    // still returns comparable IDs from one provider instance/path profile.
    return NavigationLocation::EqualsNoCase(left.pluginId, right.pluginId) && left.instanceId == right.instanceId && left.profileId == right.profileId;
}

// C1: whether a provider binds objects at all, from its interface alone (no provider I/O). A
// provider without the interface runs its contract-tested native delete; every other permanent
// delete root is pinned by Preparing on the task thread.
enum class ObjectBindingSupport : uint8_t
{
    Supported,
    Unsupported,
    Failed,
};

[[nodiscard]] ObjectBindingSupport QueryObjectBindingSupport(IFileSystem* fileSystem, HRESULT& status) noexcept
{
    status = E_POINTER;
    if (fileSystem == nullptr)
    {
        return ObjectBindingSupport::Failed;
    }
    wil::com_ptr_nothrow<IFileSystemObjectBinding> binding;
    status = fileSystem->QueryInterface(__uuidof(IFileSystemObjectBinding), binding.put_void());
    if (status == E_NOINTERFACE && ! binding)
    {
        return ObjectBindingSupport::Unsupported;
    }
    if (FAILED(status) || ! binding)
    {
        return ObjectBindingSupport::Failed;
    }
    return ObjectBindingSupport::Supported;
}

[[nodiscard]] bool TryGetFileSystemPluginIdentity(IFileSystem* fileSystem, std::wstring& pluginId, std::wstring& pluginShortId) noexcept
{
    pluginId.clear();
    pluginShortId.clear();
    if (fileSystem == nullptr)
    {
        return false;
    }

    wil::com_ptr_nothrow<IInformations> informations;
    HRESULT hr = fileSystem->QueryInterface(IID_PPV_ARGS(informations.addressof()));
    if (FAILED(hr) || ! informations)
    {
        return false;
    }

    const PluginMetaData* metadata = nullptr;
    hr                             = informations->GetMetaData(&metadata);
    if (FAILED(hr) || metadata == nullptr || metadata->id == nullptr || metadata->id[0] == L'\0')
    {
        return false;
    }

    pluginId.assign(metadata->id);
    if (metadata->shortId != nullptr)
    {
        pluginShortId.assign(metadata->shortId);
    }
    return true;
}

[[nodiscard]] HRESULT RejectPlan(PlanRejectionBucket bucket, PlanRejectionBucket* rejectionBucket) noexcept
{
    if (rejectionBucket)
    {
        *rejectionBucket = bucket;
    }
    return E_INVALIDARG;
}

[[nodiscard]] HRESULT ValidatePlanImpl(const FileOperationPlan& plan, PlanRejectionBucket* rejectionBucket, bool allowPendingPermanentConsent) noexcept
{
    if (rejectionBucket)
    {
        *rejectionBucket = PlanRejectionBucket::None;
    }

    return std::visit(
        [&](const auto& typedPlan) noexcept -> HRESULT
    {
        using Plan = std::remove_cvref_t<decltype(typedPlan)>;
        if constexpr (std::is_same_v<Plan, FileOperations::TransferPlan>)
        {
            if (! IsQualifiedEndpointValid(typedPlan.sourceEndpoint) || ! IsQualifiedEndpointValid(typedPlan.destinationEndpoint))
            {
                return RejectPlan(PlanRejectionBucket::MalformedEndpoint, rejectionBucket);
            }
            if (typedPlan.selectedItems.empty())
            {
                return RejectPlan(PlanRejectionBucket::EmptySelection, rejectionBucket);
            }
            if ((typedPlan.intent == FileOperations::TransferIntent::Copy && typedPlan.strategy != FileOperations::OperationStrategy::Copy) ||
                (typedPlan.strategy == FileOperations::OperationStrategy::Native &&
                 ! QualifiedEndpointsMatchImpl(typedPlan.sourceEndpoint, typedPlan.destinationEndpoint)))
            {
                return RejectPlan(PlanRejectionBucket::InvalidStrategy, rejectionBucket);
            }
            if (typedPlan.intent == FileOperations::TransferIntent::Move && typedPlan.strategy == FileOperations::OperationStrategy::Copy)
            {
                return RejectPlan(PlanRejectionBucket::InvalidStrategy, rejectionBucket);
            }
            if (typedPlan.destination.providerFolderPath.empty())
            {
                return RejectPlan(PlanRejectionBucket::MalformedDestination, rejectionBucket);
            }
            const bool localSource      = IsLocalFileSystemEndpointImpl(typedPlan.sourceEndpoint);
            const bool localDestination = IsLocalFileSystemEndpointImpl(typedPlan.destinationEndpoint);
            if ((localDestination && ! Common::Paths::IsSupportedLocalFileOperationPath(typedPlan.destination.providerFolderPath)) ||
                (localSource && std::ranges::any_of(typedPlan.selectedItems, [](const FileOperations::QualifiedSourceItem& item) noexcept {
                return ! Common::Paths::IsSupportedLocalFileOperationPath(item.providerPath);
            })))
            {
                return RejectPlan(PlanRejectionBucket::UnsupportedDeviceNamespace, rejectionBucket);
            }
            if (std::ranges::any_of(typedPlan.selectedItems,
                                    [](const FileOperations::QualifiedSourceItem& item) noexcept { return item.providerPath.empty(); }))
            {
                return RejectPlan(PlanRejectionBucket::MalformedSource, rejectionBucket);
            }
            if (typedPlan.moveClipboardSequence.has_value() &&
                (typedPlan.intent != FileOperations::TransferIntent::Move || typedPlan.moveClipboardSequence->windowsSequenceNumber == 0u))
            {
                return RejectPlan(PlanRejectionBucket::InvalidClipboardSequence, rejectionBucket);
            }
            if (! typedPlan.explicitMappings.empty())
            {
                if (typedPlan.explicitMappings.size() != typedPlan.selectedItems.size())
                {
                    return RejectPlan(PlanRejectionBucket::InvalidExplicitMappings, rejectionBucket);
                }
                std::vector<bool> mapped(typedPlan.selectedItems.size(), false);
                for (const FileOperations::TransferDestinationMapping& mapping : typedPlan.explicitMappings)
                {
                    if (mapping.sourceIndex >= mapped.size() || mapped[mapping.sourceIndex] || mapping.destinationProviderPath.empty())
                    {
                        return RejectPlan(PlanRejectionBucket::InvalidExplicitMappings, rejectionBucket);
                    }
                    const FileSystemPathIdentity& destinationIdentity = typedPlan.destinationEndpoint.pathIdentity.value();
                    const bool mappingInDestination =
                        EquivalentPath(destinationIdentity, typedPlan.destination.providerFolderPath, mapping.destinationProviderPath) ||
                        IsStrictDescendantPath(destinationIdentity, typedPlan.destination.providerFolderPath, mapping.destinationProviderPath);
                    if ((localDestination && ! Common::Paths::IsSupportedLocalFileOperationPath(mapping.destinationProviderPath)) || ! mappingInDestination)
                    {
                        return RejectPlan(localDestination && ! Common::Paths::IsSupportedLocalFileOperationPath(mapping.destinationProviderPath)
                                              ? PlanRejectionBucket::UnsupportedDeviceNamespace
                                              : PlanRejectionBucket::EscapingDestinationMapping,
                                          rejectionBucket);
                    }
                    mapped[mapping.sourceIndex] = true;
                }
            }
            if (QualifiedEndpointsMatchImpl(typedPlan.sourceEndpoint, typedPlan.destinationEndpoint))
            {
                const FileSystemPathIdentity& pathIdentity = typedPlan.sourceEndpoint.pathIdentity.value();
                for (size_t sourceIndex = 0; sourceIndex < typedPlan.selectedItems.size(); ++sourceIndex)
                {
                    const std::wstring& sourcePath = typedPlan.selectedItems[sourceIndex].providerPath;
                    if (typedPlan.explicitMappings.empty())
                    {
                        // The ordinary destination is destinationFolder/sourceLeaf. If the
                        // folder itself is the source or lies below it, publication must recurse
                        // into the selected item. Reject this structural envelope before binding.
                        if (EquivalentPath(pathIdentity, sourcePath, typedPlan.destination.providerFolderPath) ||
                            IsStrictDescendantPath(pathIdentity, sourcePath, typedPlan.destination.providerFolderPath))
                        {
                            return RejectPlan(PlanRejectionBucket::DestinationInsideSource, rejectionBucket);
                        }
                        continue;
                    }

                    const auto mapping = std::ranges::find_if(typedPlan.explicitMappings,
                                                              [sourceIndex](const auto& candidate) noexcept { return candidate.sourceIndex == sourceIndex; });
                    if (mapping != typedPlan.explicitMappings.end() && IsStrictDescendantPath(pathIdentity, sourcePath, mapping->destinationProviderPath))
                    {
                        return RejectPlan(PlanRejectionBucket::DestinationInsideSource, rejectionBucket);
                    }
                }
            }
            if (typedPlan.intent == FileOperations::TransferIntent::Move &&
                QualifiedEndpointsMatchImpl(typedPlan.sourceEndpoint, typedPlan.destinationEndpoint))
            {
                for (size_t sourceIndex = 0; sourceIndex < typedPlan.selectedItems.size(); ++sourceIndex)
                {
                    const std::wstring& sourcePath = typedPlan.selectedItems[sourceIndex].providerPath;
                    std::wstring destinationParent = typedPlan.destination.providerFolderPath;
                    if (! typedPlan.explicitMappings.empty())
                    {
                        const auto mapping = std::ranges::find_if(
                            typedPlan.explicitMappings, [sourceIndex](const auto& candidate) noexcept { return candidate.sourceIndex == sourceIndex; });
                        if (mapping != typedPlan.explicitMappings.end())
                        {
                            if (! TryGetFileSystemParentPath(
                                    typedPlan.destinationEndpoint.pathIdentity.value(), mapping->destinationProviderPath, destinationParent))
                            {
                                return RejectPlan(PlanRejectionBucket::InvalidExplicitMappings, rejectionBucket);
                            }
                        }
                    }
                    std::wstring sourceParent;
                    if (! TryGetFileSystemParentPath(typedPlan.sourceEndpoint.pathIdentity.value(), sourcePath, sourceParent))
                    {
                        return RejectPlan(PlanRejectionBucket::MalformedSource, rejectionBucket);
                    }
                    if (EquivalentPath(typedPlan.sourceEndpoint.pathIdentity.value(), sourceParent, destinationParent))
                    {
                        return RejectPlan(PlanRejectionBucket::SameFolderMove, rejectionBucket);
                    }
                }
            }
            return S_OK;
        }
        else if constexpr (std::is_same_v<Plan, FileOperations::DeletePlan>)
        {
            if (! IsQualifiedEndpointValid(typedPlan.endpoint))
            {
                return RejectPlan(PlanRejectionBucket::MalformedEndpoint, rejectionBucket);
            }
            if (typedPlan.selectedItems.empty())
            {
                return RejectPlan(PlanRejectionBucket::EmptySelection, rejectionBucket);
            }
            if (std::ranges::any_of(typedPlan.selectedItems,
                                    [](const FileOperations::QualifiedSourceItem& item) noexcept { return item.providerPath.empty(); }))
            {
                return RejectPlan(PlanRejectionBucket::MalformedSource, rejectionBucket);
            }
            if (IsLocalFileSystemEndpointImpl(typedPlan.endpoint) && std::ranges::any_of(typedPlan.selectedItems,
                                                                                         [](const FileOperations::QualifiedSourceItem& item) noexcept
            { return ! Common::Paths::IsSupportedLocalFileOperationPath(item.providerPath); }))
            {
                return RejectPlan(PlanRejectionBucket::UnsupportedDeviceNamespace, rejectionBucket);
            }
            // Ordinary Permanent Delete pins its roots before asking on the task.
            // Regular-file archive cleanup requires the exact versions read by the archive command.
            if (FileOperations::IsArchiveCleanup(typedPlan.origin) &&
                (typedPlan.mode != FileOperations::DeleteMode::Permanent || typedPlan.recursive || typedPlan.nativeAuthority ||
                 std::ranges::any_of(typedPlan.selectedItems,
                                     [&](const FileOperations::QualifiedSourceItem& item) noexcept
            {
                return ! item.ingressSnapshot.has_value() || item.ingressSnapshot->objectId.empty() || item.ingressSnapshot->revisionId.empty() ||
                       item.ingressSnapshot->pathProfileId != typedPlan.endpoint.profileId;
            })))
            {
                return RejectPlan(PlanRejectionBucket::MalformedSource, rejectionBucket);
            }
            if (typedPlan.nativeAuthority && std::ranges::any_of(typedPlan.selectedItems, [](const FileOperations::QualifiedSourceItem& item) noexcept {
                return item.ingressSnapshot.has_value();
            }))
            {
                return RejectPlan(PlanRejectionBucket::MalformedSource, rejectionBucket);
            }
            if (typedPlan.mode == FileOperations::DeleteMode::Permanent && ! typedPlan.initialConsent.has_value() && ! allowPendingPermanentConsent)
            {
                return RejectPlan(PlanRejectionBucket::MissingDestructiveConsent, rejectionBucket);
            }
            if (typedPlan.initialConsent.has_value() && typedPlan.initialConsent->taskNonce == 0u)
            {
                return RejectPlan(PlanRejectionBucket::MissingDestructiveConsent, rejectionBucket);
            }
            return S_OK;
        }
        else if constexpr (std::is_same_v<Plan, FileOperations::ArchiveTaskAdmission>)
        {
            if (! FileOperations::IsArchiveTaskOperation(typedPlan.operation) || ! IsQualifiedEndpointValid(typedPlan.endpoint) ||
                ! IsLocalFileSystemEndpointImpl(typedPlan.endpoint))
                return RejectPlan(PlanRejectionBucket::MalformedEndpoint, rejectionBucket);
            if (! Common::Paths::IsSupportedLocalFileOperationPath(typedPlan.targetPath.native()))
                return RejectPlan(PlanRejectionBucket::MalformedDestination, rejectionBucket);
            if (typedPlan.selectedItems.empty())
                return RejectPlan(PlanRejectionBucket::EmptySelection, rejectionBucket);
            for (const auto& source : typedPlan.selectedItems)
            {
                if (! IsQualifiedEndpointValid(source.endpoint) || ! IsLocalFileSystemEndpointImpl(source.endpoint))
                    return RejectPlan(PlanRejectionBucket::MalformedEndpoint, rejectionBucket);
                if (! Common::Paths::IsSupportedLocalFileOperationPath(source.providerPath))
                    return RejectPlan(PlanRejectionBucket::MalformedSource, rejectionBucket);
            }
            return S_OK;
        }
        else if constexpr (std::is_same_v<Plan, FileOperations::CreateDirectoryAdmission>)
        {
            if (! IsQualifiedEndpointValid(typedPlan.endpoint))
                return RejectPlan(PlanRejectionBucket::MalformedEndpoint, rejectionBucket);
            const auto& parent    = typedPlan.providerParentPath.native();
            const auto& candidate = typedPlan.candidateProviderPath.native();
            if (parent.empty() || candidate.empty() || typedPlan.providerCollisionKey.empty())
                return RejectPlan(PlanRejectionBucket::MalformedDestination, rejectionBucket);
            if (IsLocalFileSystemEndpointImpl(typedPlan.endpoint) &&
                (! Common::Paths::IsSupportedLocalFileOperationPath(parent) || ! Common::Paths::IsSupportedLocalFileOperationPath(candidate)))
                return RejectPlan(PlanRejectionBucket::UnsupportedDeviceNamespace, rejectionBucket);
            std::wstring derivedParent;
            const auto& identity = typedPlan.endpoint.pathIdentity.value();
            if (! TryGetFileSystemParentPath(identity, candidate, derivedParent) || ! EquivalentPath(identity, parent, derivedParent))
                return RejectPlan(PlanRejectionBucket::EscapingDestinationMapping, rejectionBucket);
            return S_OK;
        }
        else
        {
            const bool scheduledRename =
                typedPlan.origin == FileOperations::RenameOrigin::BatchRename || typedPlan.origin == FileOperations::RenameOrigin::ChangeCase;
            const bool originValid = typedPlan.origin == FileOperations::RenameOrigin::InlineRename || scheduledRename;
            if (! originValid || ! IsQualifiedEndpointValid(typedPlan.endpoint) || typedPlan.finalMappings.empty())
            {
                return RejectPlan(! originValid || typedPlan.finalMappings.empty() ? PlanRejectionBucket::InvalidRename
                                                                                   : PlanRejectionBucket::MalformedEndpoint,
                                  rejectionBucket);
            }
            for (const FileOperations::RenameStep& step : typedPlan.finalMappings)
            {
                // An inline rename publishes with its join and collision key pending; Preparing
                // fills both from the provider's contract before any interlock or mutation.
                const bool joinPending =
                    typedPlan.origin == FileOperations::RenameOrigin::InlineRename && step.providerJoinedPath.empty() && step.providerCollisionKey.empty();
                if (step.source.providerPath.empty() || step.finalLeafName.empty() ||
                    (! joinPending && (step.providerJoinedPath.empty() || step.providerCollisionKey.empty())))
                {
                    return RejectPlan(PlanRejectionBucket::InvalidRename, rejectionBucket);
                }
                // A leaf never spells a path. This check is lexical and needs no provider I/O, so it
                // stays at admission even when the provider join is filled in Preparing.
                const std::wstring_view leafSeparators =
                    typedPlan.endpoint.pathIdentity.has_value() ? std::wstring_view(typedPlan.endpoint.pathIdentity->acceptedSeparators) : L"\\/";
                if (step.finalLeafName.find_first_of(leafSeparators) != std::wstring::npos)
                {
                    return RejectPlan(PlanRejectionBucket::InvalidRename, rejectionBucket);
                }
                if (IsLocalFileSystemEndpointImpl(typedPlan.endpoint) && ! Common::Paths::IsSupportedLocalFileOperationPath(step.source.providerPath))
                {
                    return RejectPlan(PlanRejectionBucket::UnsupportedDeviceNamespace, rejectionBucket);
                }
            }
            if (scheduledRename && std::ranges::any_of(typedPlan.finalMappings,
                                                       [&](const FileOperations::RenameStep& step) noexcept
            {
                if (step.providerParentKey.empty() || step.providerSourceCollisionKey.empty())
                    return true;
                if (typedPlan.scheduledProbed)
                    return step.source.ingressSnapshot.has_value();
                return ! step.source.ingressSnapshot.has_value() || step.source.ingressSnapshot->objectId.empty() ||
                       step.source.ingressSnapshot->pathProfileId != typedPlan.endpoint.profileId;
            }))
            {
                return RejectPlan(PlanRejectionBucket::MalformedSource, rejectionBucket);
            }
            if (scheduledRename && ! typedPlan.scheduledProbed)
            {
                std::unordered_set<std::string> sourceIdentities;
                sourceIdentities.reserve(typedPlan.finalMappings.size());
                for (const FileOperations::RenameStep& step : typedPlan.finalMappings)
                {
                    const std::vector<std::byte>& objectId = step.source.ingressSnapshot->objectId;
                    const std::string identityKey(reinterpret_cast<const char*>(objectId.data()), objectId.size());
                    if (! sourceIdentities.emplace(identityKey).second)
                    {
                        // A physical object has one state transition. Treat hard-link/path
                        // aliases as a duplicate source rather than inventing row ordering.
                        return RejectPlan(PlanRejectionBucket::InvalidRename, rejectionBucket);
                    }
                }
            }
            if (typedPlan.origin == FileOperations::RenameOrigin::InlineRename)
            {
                if (typedPlan.scheduledProbed || ! typedPlan.schedule.layers.empty() || ! typedPlan.schedule.cycleOperationIndices.empty())
                {
                    return RejectPlan(PlanRejectionBucket::InvalidRename, rejectionBucket);
                }
                return S_OK;
            }
            if (! typedPlan.schedule.cycleOperationIndices.empty())
            {
                return RejectPlan(PlanRejectionBucket::InvalidRename, rejectionBucket);
            }
            std::vector<bool> scheduled(typedPlan.finalMappings.size(), false);
            size_t scheduledCount = 0u;
            for (const BatchRenameExecutionLayer& layer : typedPlan.schedule.layers)
            {
                if (layer.operationIndices.empty())
                {
                    return RejectPlan(PlanRejectionBucket::InvalidRename, rejectionBucket);
                }
                for (const size_t index : layer.operationIndices)
                {
                    if (index >= scheduled.size() || scheduled[index])
                    {
                        return RejectPlan(PlanRejectionBucket::InvalidRename, rejectionBucket);
                    }
                    scheduled[index] = true;
                    ++scheduledCount;
                }
            }
            return scheduledCount == typedPlan.finalMappings.size() ? S_OK : RejectPlan(PlanRejectionBucket::InvalidRename, rejectionBucket);
        }
    },
        plan);
}

[[nodiscard]] std::wstring_view PlanRejectionBucketToString(PlanRejectionBucket bucket) noexcept
{
    switch (bucket)
    {
        case PlanRejectionBucket::None: return L"none";
        case PlanRejectionBucket::UnsupportedOperation: return L"unsupported-operation";
        case PlanRejectionBucket::MissingFileSystem: return L"missing-filesystem";
        case PlanRejectionBucket::EmptySelection: return L"empty-selection";
        case PlanRejectionBucket::MalformedEndpoint: return L"malformed-endpoint";
        case PlanRejectionBucket::MalformedSource: return L"malformed-source";
        case PlanRejectionBucket::MalformedDestination: return L"malformed-destination";
        case PlanRejectionBucket::UnsupportedDeviceNamespace: return L"unsupported-device-namespace";
        case PlanRejectionBucket::EscapingDestinationMapping: return L"escaping-destination-mapping";
        case PlanRejectionBucket::DestinationInsideSource: return L"destination-inside-source";
        case PlanRejectionBucket::SameFolderMove: return L"same-folder-move";
        case PlanRejectionBucket::InvalidStrategy: return L"invalid-strategy";
        case PlanRejectionBucket::MixedSourceEndpoint: return L"mixed-source-endpoint";
        case PlanRejectionBucket::InvalidExplicitMappings: return L"invalid-explicit-mappings";
        case PlanRejectionBucket::InvalidClipboardSequence: return L"invalid-clipboard-sequence";
        case PlanRejectionBucket::MissingDestructiveConsent: return L"missing-destructive-consent";
        case PlanRejectionBucket::InvalidRename: return L"invalid-rename";
        case PlanRejectionBucket::InvalidDestinationName: return L"invalid-destination-name";
    }
    return L"unknown";
}

[[nodiscard]] uint64_t PlanPayloadBytes(const FileOperationPlan& plan) noexcept
{
    const auto stringBytes   = [](std::wstring_view value) noexcept -> uint64_t { return static_cast<uint64_t>(value.size()) * sizeof(wchar_t); };
    const auto endpointBytes = [&](const FileOperations::QualifiedEndpoint& endpoint) noexcept -> uint64_t
    {
        uint64_t bytes = stringBytes(endpoint.pluginId) + stringBytes(endpoint.instanceId) + stringBytes(endpoint.profileId) + stringBytes(endpoint.rootId);
        if (endpoint.pathIdentity.has_value())
        {
            bytes += sizeof(endpoint.pathIdentity->pathTextStableIdentity) + sizeof(endpoint.pathIdentity->componentComparison) +
                     sizeof(endpoint.pathIdentity->preferredSeparator) + stringBytes(endpoint.pathIdentity->acceptedSeparators) +
                     sizeof(endpoint.pathIdentity->casePreserving) + sizeof(endpoint.pathIdentity->caseOnlyRename);
        }
        return bytes;
    };
    const auto itemBytes = [&](const FileOperations::QualifiedSourceItem& item) noexcept -> uint64_t
    {
        uint64_t bytes = stringBytes(item.providerPath);
        if (item.ingressSnapshot.has_value())
        {
            bytes += static_cast<uint64_t>(item.ingressSnapshot->objectId.size() + item.ingressSnapshot->revisionId.size());
            bytes += stringBytes(item.ingressSnapshot->pathProfileId);
        }
        return bytes;
    };

    return std::visit(
        [&](const auto& typedPlan) noexcept -> uint64_t
    {
        using Plan     = std::remove_cvref_t<decltype(typedPlan)>;
        uint64_t bytes = 0;
        if constexpr (std::is_same_v<Plan, FileOperations::TransferPlan>)
        {
            bytes += endpointBytes(typedPlan.sourceEndpoint) + endpointBytes(typedPlan.destinationEndpoint);
            bytes += stringBytes(typedPlan.destination.providerFolderPath);
            for (const auto& item : typedPlan.selectedItems)
                bytes += itemBytes(item);
            for (const auto& mapping : typedPlan.explicitMappings)
                bytes += sizeof(mapping.sourceIndex) + stringBytes(mapping.destinationProviderPath);
        }
        else if constexpr (std::is_same_v<Plan, FileOperations::DeletePlan>)
        {
            bytes += endpointBytes(typedPlan.endpoint);
            for (const auto& item : typedPlan.selectedItems)
                bytes += itemBytes(item);
        }
        else if constexpr (std::is_same_v<Plan, FileOperations::ArchiveTaskAdmission>)
        {
            bytes += endpointBytes(typedPlan.endpoint) + stringBytes(typedPlan.targetPath.native());
            for (const auto& source : typedPlan.selectedItems)
                bytes += endpointBytes(source.endpoint) + stringBytes(source.providerPath);
        }
        else if constexpr (std::is_same_v<Plan, FileOperations::CreateDirectoryAdmission>)
        {
            bytes += endpointBytes(typedPlan.endpoint) + stringBytes(typedPlan.providerParentPath.native()) +
                     stringBytes(typedPlan.candidateProviderPath.native()) + stringBytes(typedPlan.providerCollisionKey);
        }
        else
        {
            bytes += endpointBytes(typedPlan.endpoint);
            for (const auto& step : typedPlan.finalMappings)
                bytes += itemBytes(step.source) + stringBytes(step.finalLeafName) + stringBytes(step.providerJoinedPath) + stringBytes(step.providerParentKey) +
                         stringBytes(step.providerSourceCollisionKey) + stringBytes(step.providerCollisionKey);
            for (const BatchRenameExecutionLayer& layer : typedPlan.schedule.layers)
                bytes += static_cast<uint64_t>(layer.operationIndices.size()) * sizeof(size_t);
        }
        return bytes;
    },
        plan);
}

[[nodiscard]] uint64_t PlanSourceCount(const FileOperationPlan& plan) noexcept
{
    return std::visit(
        [](const auto& typedPlan) noexcept -> uint64_t
    {
        using Plan = std::remove_cvref_t<decltype(typedPlan)>;
        if constexpr (std::is_same_v<Plan, FileOperations::RenamePlan>)
            return static_cast<uint64_t>(typedPlan.finalMappings.size());
        else if constexpr (std::is_same_v<Plan, FileOperations::CreateDirectoryAdmission>)
            return 1u;
        else
            return static_cast<uint64_t>(typedPlan.selectedItems.size());
    },
        plan);
}

[[nodiscard]] std::wstring CanonicalInstanceId(std::wstring_view instanceId)
{
    if (instanceId.empty())
    {
        return L"host/default";
    }
    return std::format(L"host/context/{}", instanceId);
}

struct FileSystemCapabilitiesV2
{
    std::wstring providerId;
    std::wstring pathProfileId;
    std::wstring rootId;
    bool copyOperation                                            = false;
    bool moveOperation                                            = false;
    bool nativeMoveOperation                                      = false;
    bool renameOperation                                          = false;
    bool createDirectoryOperation                                 = false;
    bool read                                                     = false;
    bool write                                                    = false;
    bool deleteOperation                                          = false;
    bool properties                                               = false;
    bool recycleOperation                                         = false;
    bool boundDelete                                              = false;
    bool conditionalDelete                                        = false;
    bool exclusiveStage                                           = false;
    bool conditionalPublish                                       = false;
    bool committedSize                                            = false;
    bool preserveFileLink                                         = false;
    bool preserveDirectoryLink                                    = false;
    bool retargetInTree                                           = false;
    bool exactLinkRemoval                                         = false;
    bool verificationHostReadback                                 = false;
    bool verificationProviderBlake3Proof                          = false;
    bool verificationWriterDigestProof                            = false; // R3-2
    bool verificationCapabilityCheckDeferred                      = false;
    bool cancellationAbort                                        = false;
    bool cancellationDeadline                                     = false;
    FileOperations::CancellationRouteClass cancellationRouteClass = FileOperations::CancellationRouteClass::Uncontained;
    uint32_t providerWatchdogTimeoutMs                            = 0u;
    uint64_t maxComponentUtf16                                    = 0u;
    FileSystemNamespaceKind namespaceKind                         = FILESYSTEM_NAMESPACE_PROVIDER_VIRTUAL_FOLDER;
    std::optional<FileSystemPathIdentity> pathIdentity;

    // Retained only while the host is assembling the current plan. It lets pair
    // admission ask the provider's typed directional peer policy without copying
    // JSON lists into a second authority.
    wil::com_ptr<IFileSystem> routeFileSystem;
    std::wstring routePath;
};

[[nodiscard]] bool HasStablePathIdentity(const FileSystemCapabilitiesV2& capabilities) noexcept
{
    return capabilities.pathIdentity.has_value() && capabilities.pathIdentity->pathTextStableIdentity;
}

[[nodiscard]] bool HasContainedCancellationRoute(const FileSystemCapabilitiesV2& capabilities) noexcept
{
    return capabilities.cancellationRouteClass != FileOperations::CancellationRouteClass::Uncontained;
}

[[nodiscard]] bool SamePathIdentityContract(const FileSystemPathIdentity& left, const FileSystemPathIdentity& right) noexcept
{
    return left.pathTextStableIdentity == right.pathTextStableIdentity && left.componentComparison == right.componentComparison &&
           left.preferredSeparator == right.preferredSeparator && left.acceptedSeparators == right.acceptedSeparators &&
           left.casePreserving == right.casePreserving && left.caseOnlyRename == right.caseOnlyRename;
}

enum class RecycleAvailability : uint8_t
{
    Unknown,
    Available,
    Unavailable,
};

[[nodiscard]] RecycleAvailability GetRecycleAvailability(const FileSystemCapabilitiesV2& capabilities) noexcept
{
    if (! capabilities.recycleOperation)
        return RecycleAvailability::Unavailable;
    // Local publishes the guarded Shell route. The Shell can refuse an individual
    // file or folder, including on a redirected network path.
    return NavigationLocation::EqualsNoCase(capabilities.providerId, L"builtin/file-system") ? RecycleAvailability::Unknown : RecycleAvailability::Available;
}

[[nodiscard]] FileOperations::DeleteMode ResolveDeleteMode(const FileSystemCapabilitiesV2& capabilities, FileSystemFlags flags) noexcept
{
    return (flags & FILESYSTEM_FLAG_USE_RECYCLE_BIN) != 0 && GetRecycleAvailability(capabilities) != RecycleAvailability::Unavailable
               ? FileOperations::DeleteMode::Recycle
               : FileOperations::DeleteMode::Permanent;
}

[[nodiscard]] bool CapabilitiesAllowSameFileSystemOperation(const FileSystemCapabilitiesV2& capabilities,
                                                            FileSystemOperation operation,
                                                            FileSystemFlags flags = FILESYSTEM_FLAG_NONE) noexcept
{
    if (! HasStablePathIdentity(capabilities) || ! HasContainedCancellationRoute(capabilities))
    {
        return false;
    }
    switch (operation)
    {
        case FILESYSTEM_COPY: return capabilities.copyOperation;
        case FILESYSTEM_MOVE: return capabilities.moveOperation;
        case FILESYSTEM_DELETE: return ResolveDeleteMode(capabilities, flags) == FileOperations::DeleteMode::Recycle || capabilities.deleteOperation;
        case FILESYSTEM_RENAME: return capabilities.renameOperation;
        case FILESYSTEM_CREATE_DIRECTORY: return capabilities.createDirectoryOperation;
        default: return true;
    }
}

[[nodiscard]] std::vector<FolderView::RemovalDisposition> BuildDenseRemovedSourceDispositions(const FolderWindow::FileOperationCompletedEvent& event)
{
    std::vector<FolderView::RemovalDisposition> dispositions(event.sourcePaths.size(), FolderView::RemovalDisposition::Retained);
    for (const FolderWindow::FileOperationItemOutcome& outcome : event.itemOutcomes)
    {
        if (outcome.sourceIndex < dispositions.size())
        {
            dispositions[outcome.sourceIndex] = outcome.sourceDisposition == FileOperations::SourceDisposition::Removed
                                                    ? FolderView::RemovalDisposition::Removed
                                                    : FolderView::RemovalDisposition::Retained;
        }
    }
    return dispositions;
}

// The typed route interface is mandatory for executable admission. Capability JSON is
// diagnostics-only and is never consulted here.
void ReportCapabilitiesContractViolationOnce(const IFileSystem* fileSystem, std::wstring_view pluginId, HRESULT hr) noexcept
{
    static std::mutex reportedMutex;
    static std::unordered_set<const IFileSystem*> reportedProviders;

    {
        // The only throwing operation here is the set insertion, and that only throws
        // std::bad_alloc; per the repo exception policy allocation failure terminates
        // (this function is noexcept), so no catch is needed.
        const std::lock_guard lock(reportedMutex);
        if (! reportedProviders.insert(fileSystem).second)
        {
            return;
        }
    }

    Debug::Error(L"FolderWindow filesystem provider '{}' violates the mandatory typed route contract (hr=0x{:08X}); "
                 L"capability-gated operations are disabled for this instance.",
                 pluginId.empty() ? std::wstring_view(L"<unknown>") : pluginId,
                 static_cast<unsigned long>(hr));
}

[[nodiscard]] std::optional<FileSystemCapabilitiesV2> TryGetCapabilities(IFileSystem* fileSystem,
                                                                         std::wstring_view path,
                                                                         FileSystemOperation operation,
                                                                         std::wstring_view pluginId = {}) noexcept
{
    if (! fileSystem)
    {
        return std::nullopt;
    }
    if (path.empty())
    {
        Debug::Error(L"FolderWindow capability query rejected an empty provider path for plugin '{}'.", pluginId);
        return std::nullopt;
    }

    const ULONGLONG capabilityQueryStart       = GetTickCount64();
    FileSystemRouteContract::QueryResult query = FileSystemRouteContract::Query(fileSystem, path, operation, pluginId);
    const ULONGLONG capabilityQueryElapsed     = GetTickCount64() - capabilityQueryStart;
    if (query.state != FileSystemRouteContract::QueryState::Available)
    {
        if (query.state == FileSystemRouteContract::QueryState::ContractViolation)
        {
            ReportCapabilitiesContractViolationOnce(fileSystem, pluginId, query.status);
        }
        return std::nullopt;
    }

    const FileSystemRouteContract::Snapshot& facts = query.snapshot;
    FileSystemCapabilitiesV2 capabilities{
        .providerId                          = facts.providerId,
        .pathProfileId                       = facts.pathProfileId,
        .rootId                              = facts.rootId,
        .copyOperation                       = facts.copyOperation,
        .moveOperation                       = facts.moveOperation,
        .nativeMoveOperation                 = facts.nativeMoveOperation,
        .renameOperation                     = facts.renameOperation,
        .createDirectoryOperation            = facts.createDirectoryOperation,
        .read                                = facts.read,
        .write                               = facts.write,
        .deleteOperation                     = facts.deleteOperation,
        .properties                          = facts.properties,
        .recycleOperation                    = facts.recycleOperation,
        .boundDelete                         = facts.boundDelete,
        .conditionalDelete                   = facts.conditionalDelete,
        .exclusiveStage                      = facts.exclusiveStage,
        .conditionalPublish                  = facts.conditionalPublish,
        .committedSize                       = facts.committedSize,
        .preserveFileLink                    = facts.preserveFileLink,
        .preserveDirectoryLink               = facts.preserveDirectoryLink,
        .retargetInTree                      = facts.retargetInTree,
        .exactLinkRemoval                    = facts.exactLinkRemoval,
        .verificationHostReadback            = (facts.proofFlags & FILESYSTEM_ROUTE_PROOF_HOST_READBACK) != 0u,
        .verificationProviderBlake3Proof     = (facts.proofFlags & FILESYSTEM_ROUTE_PROOF_PROVIDER_BLAKE3) != 0u,
        .verificationWriterDigestProof       = (facts.proofFlags & FILESYSTEM_ROUTE_PROOF_WRITER_DIGEST) != 0u,
        .verificationCapabilityCheckDeferred = capabilityQueryElapsed > kVerificationCapabilityUiBudgetMs
#ifdef ENABLE_TESTS
                                               || g_forceVerificationCapabilityBudgetExceeded.load(std::memory_order_acquire)
#endif
            ,
        .cancellationAbort    = facts.cancellationAbort,
        .cancellationDeadline = facts.cancellationDeadline,
        .cancellationRouteClass =
            facts.cancellationRoute == FILESYSTEM_CANCELLATION_BOUNDED
                ? FileOperations::CancellationRouteClass::Bounded
                : (facts.cancellationRoute == FILESYSTEM_CANCELLATION_PROVIDER_WATCHDOG ? FileOperations::CancellationRouteClass::ProviderWatchdog
                                                                                        : FileOperations::CancellationRouteClass::Uncontained),
        .providerWatchdogTimeoutMs = facts.providerWatchdogTimeoutMs,
        .maxComponentUtf16         = facts.maxComponentUtf16,
        .namespaceKind             = facts.namespaceKind,
        .pathIdentity              = facts.pathIdentity,
        .routeFileSystem           = fileSystem,
        .routePath                 = std::wstring(path),
    };
    return capabilities;
}

[[nodiscard]] std::optional<FileSystemPathIdentity> TryGetStablePathIdentity(IFileSystem* fileSystem,
                                                                             std::wstring_view providerPath,
                                                                             std::wstring_view pluginId) noexcept
{
    const std::optional<FileSystemCapabilitiesV2> capabilities = TryGetCapabilities(fileSystem, providerPath, FILESYSTEM_RENAME, pluginId);
    if (! capabilities.has_value() || ! HasStablePathIdentity(capabilities.value()))
    {
        return std::nullopt;
    }
    return capabilities->pathIdentity;
}

[[nodiscard]] bool CanSameFileSystemOperationFromCapabilities(IFileSystem* fileSystem,
                                                              std::wstring_view providerPath,
                                                              FileSystemOperation operation,
                                                              std::wstring_view pluginId = {},
                                                              FileSystemFlags flags      = FILESYSTEM_FLAG_NONE) noexcept
{
    const std::optional<FileSystemCapabilitiesV2> capabilities = TryGetCapabilities(fileSystem, providerPath, operation, pluginId);
    if (! capabilities.has_value() || ! HasContainedCancellationRoute(capabilities.value()))
    {
        return false;
    }

    if (operation != FILESYSTEM_MOVE || (capabilities->moveOperation && capabilities->nativeMoveOperation))
    {
        return CapabilitiesAllowSameFileSystemOperation(capabilities.value(), operation, flags);
    }

    const std::optional<FileSystemCapabilitiesV2> copyCapabilities = TryGetCapabilities(fileSystem, providerPath, FILESYSTEM_COPY, pluginId);
    return copyCapabilities.has_value() && HasContainedCancellationRoute(copyCapabilities.value()) &&
           CapabilitiesAllowSameFileSystemOperation(copyCapabilities.value(), FILESYSTEM_COPY);
}

[[nodiscard]] bool TypedPeerAllows(const FileSystemCapabilitiesV2& capabilities,
                                   FileSystemOperation operation,
                                   FileSystemTransferPeerRole role,
                                   std::wstring_view otherPluginId) noexcept
{
    if (! capabilities.routeFileSystem || capabilities.routePath.empty() || otherPluginId.empty())
    {
        return false;
    }
    const FileSystemRouteContract::BooleanResult result =
        FileSystemRouteContract::QueryTransferPeerAllowed(capabilities.routeFileSystem.get(), capabilities.routePath, operation, role, otherPluginId);
    return result.state == FileSystemRouteContract::QueryState::Available && result.value;
}

[[nodiscard]] bool CanCrossFileSystemCopyMove(IFileSystem* sourceFileSystem,
                                              std::wstring_view sourceProviderPath,
                                              std::wstring_view sourcePluginId,
                                              IFileSystem* destinationFileSystem,
                                              std::wstring_view destinationProviderPath,
                                              std::wstring_view destinationPluginId,
                                              FileSystemOperation operation) noexcept
{
    if (operation != FILESYSTEM_COPY && operation != FILESYSTEM_MOVE)
    {
        return false;
    }

    const FileSystemOperation pairOperation                  = operation == FILESYSTEM_MOVE ? FILESYSTEM_COPY : operation;
    const std::optional<FileSystemCapabilitiesV2> sourceCaps = TryGetCapabilities(sourceFileSystem, sourceProviderPath, pairOperation, sourcePluginId);
    const std::optional<FileSystemCapabilitiesV2> destCaps =
        TryGetCapabilities(destinationFileSystem, destinationProviderPath, pairOperation, destinationPluginId);
    if (! sourceCaps.has_value() || ! destCaps.has_value() || ! HasStablePathIdentity(sourceCaps.value()) || ! HasStablePathIdentity(destCaps.value()) ||
        ! HasContainedCancellationRoute(sourceCaps.value()) || ! HasContainedCancellationRoute(destCaps.value()))
    {
        return false;
    }

    if (! sourceCaps->read || ! destCaps->write)
    {
        return false;
    }

    if (operation == FILESYSTEM_MOVE)
    {
        const std::optional<FileSystemCapabilitiesV2> sourceMoveCaps =
            TryGetCapabilities(sourceFileSystem, sourceProviderPath, FILESYSTEM_MOVE, sourcePluginId);
        const std::optional<FileSystemCapabilitiesV2> destinationMoveCaps =
            TryGetCapabilities(destinationFileSystem, destinationProviderPath, FILESYSTEM_MOVE, destinationPluginId);
        if (! sourceMoveCaps.has_value() || ! destinationMoveCaps.has_value() || ! HasContainedCancellationRoute(sourceMoveCaps.value()) ||
            ! HasContainedCancellationRoute(destinationMoveCaps.value()))
        {
            return false;
        }
    }

    return TypedPeerAllows(sourceCaps.value(), FILESYSTEM_COPY, FILESYSTEM_TRANSFER_PEER_EXPORT, destinationPluginId) &&
           TypedPeerAllows(destCaps.value(), FILESYSTEM_COPY, FILESYSTEM_TRANSFER_PEER_IMPORT, sourcePluginId);
}

[[nodiscard]] bool CapabilityPairAllowsCrossFileSystemCopyMove(const FileSystemCapabilitiesV2& sourceCaps,
                                                               std::wstring_view sourcePluginId,
                                                               const FileSystemCapabilitiesV2& destinationCaps,
                                                               std::wstring_view destinationPluginId,
                                                               FileSystemOperation operation) noexcept
{
    if ((operation != FILESYSTEM_COPY && operation != FILESYSTEM_MOVE) || ! HasStablePathIdentity(sourceCaps) || ! HasStablePathIdentity(destinationCaps) ||
        ! HasContainedCancellationRoute(sourceCaps) || ! HasContainedCancellationRoute(destinationCaps) || ! sourceCaps.read || ! destinationCaps.write)
    {
        return false;
    }

    return TypedPeerAllows(sourceCaps, operation, FILESYSTEM_TRANSFER_PEER_EXPORT, destinationPluginId) &&
           TypedPeerAllows(destinationCaps, operation, FILESYSTEM_TRANSFER_PEER_IMPORT, sourcePluginId);
}

[[nodiscard]] FileOperations::ObjectBindingResult CaptureBoundObjectAuthorityImpl(wil::com_ptr<IFileSystemBoundObject> bound,
                                                                                  std::wstring_view pathProfileId) noexcept
{
    FileOperations::ObjectBindingResult result{};
    if (! bound)
    {
        result.state  = FileOperations::ObjectBindingState::ProviderContractViolation;
        result.status = E_UNEXPECTED;
        return result;
    }

    FileSystemBoundObjectSnapshot snapshot{};
    snapshot.sizeBytes                        = sizeof(snapshot);
    const HRESULT snapshotHr                  = bound->GetSnapshot(&snapshot);
    constexpr uint32_t kMaxIdentityTokenBytes = 64u * 1024u;
    const bool kindValid                      = snapshot.kind >= FILESYSTEM_BOUND_REGULAR_FILE && snapshot.kind <= FILESYSTEM_BOUND_OTHER;
    const bool objectValid                    = snapshot.objectId != nullptr && snapshot.objectIdBytes > 0u && snapshot.objectIdBytes <= kMaxIdentityTokenBytes;
    const bool revisionValid = (snapshot.revisionIdBytes == 0u && snapshot.revisionId == nullptr) ||
                               (snapshot.revisionIdBytes > 0u && snapshot.revisionIdBytes <= kMaxIdentityTokenBytes && snapshot.revisionId != nullptr);
    if (FAILED(snapshotHr))
    {
        result.state  = FileOperations::ObjectBindingState::Indeterminate;
        result.status = snapshotHr;
        return result;
    }
    if (snapshot.sizeBytes != sizeof(snapshot) || ! kindValid || ! objectValid || ! revisionValid)
    {
        Debug::Error(L"File Operations object-binding provider returned a malformed successful snapshot.");
        result.state  = FileOperations::ObjectBindingState::ProviderContractViolation;
        result.status = HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        return result;
    }

    result.authority.boundObject = std::move(bound);
    result.authority.identity.pathProfileId.assign(pathProfileId);
    const auto* objectBegin = static_cast<const std::byte*>(snapshot.objectId);
    result.authority.identity.objectId.assign(objectBegin, objectBegin + snapshot.objectIdBytes);
    if (snapshot.revisionIdBytes > 0u)
    {
        const auto* revisionBegin = static_cast<const std::byte*>(snapshot.revisionId);
        result.authority.identity.revisionId.assign(revisionBegin, revisionBegin + snapshot.revisionIdBytes);
    }
    result.authority.kind               = static_cast<FileSystemBoundObjectKind>(snapshot.kind);
    result.authority.committedSizeBytes = snapshot.committedSizeBytes;
    result.state                        = FileOperations::ObjectBindingState::Bound;
    result.status                       = S_OK;
    return result;
}

[[nodiscard]] HRESULT CrossCheckBoundObjectIdentityImpl(const FileOperations::BoundObjectAuthority& expected,
                                                        const FileOperations::BoundObjectAuthority& current,
                                                        bool& sameObject,
                                                        bool& sameRevision) noexcept
{
    sameObject   = false;
    sameRevision = false;
    if (! expected.boundObject || ! current.boundObject || expected.identity.objectId.empty() || current.identity.objectId.empty() ||
        expected.identity.pathProfileId.empty() || expected.identity.pathProfileId != current.identity.pathProfileId)
    {
        return E_INVALIDARG;
    }

    BOOL providerSame    = FALSE;
    const HRESULT sameHr = expected.boundObject->IsSameObject(current.boundObject.get(), &providerSame);
    if (FAILED(sameHr))
    {
        return sameHr;
    }

    const bool snapshotSame = expected.identity.objectId == current.identity.objectId;
    if ((providerSame != FALSE) != snapshotSame)
    {
        Debug::Error(L"File Operations provider IsSameObject result disagrees with its immutable object identity snapshot.");
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    sameObject   = snapshotSame;
    sameRevision = expected.identity.revisionId == current.identity.revisionId;
    return S_OK;
}
} // namespace

#ifdef ENABLE_TESTS
void SetFileOpsVerificationCapabilityBudgetExceededForSelfTest(bool enabled) noexcept
{
    g_forceVerificationCapabilityBudgetExceeded.store(enabled, std::memory_order_release);
}
#endif

HRESULT FileOperations::CrossCheckBoundObjectIdentity(const BoundObjectAuthority& expected,
                                                      const BoundObjectAuthority& current,
                                                      bool& sameObject,
                                                      bool& sameRevision) noexcept
{
    return CrossCheckBoundObjectIdentityImpl(expected, current, sameObject, sameRevision);
}

HRESULT FileOperations::ValidatePlan(const FileOperationPlan& plan, PlanRejectionBucket* rejectionBucket) noexcept
{
    return ValidatePlanImpl(plan, rejectionBucket, false);
}

HRESULT FileOperations::ValidatePlan(const FileOperationPlan& plan, PlanRejectionBucket* rejectionBucket, const bool allowPendingPermanentConsent) noexcept
{
    return ValidatePlanImpl(plan, rejectionBucket, allowPendingPermanentConsent);
}

std::optional<FileOperations::OperationStrategy> FileOperations::SelectMoveStrategy(const MoveStrategyQualificationFacts& facts) noexcept
{
    if (facts.nativeMoveQualified)
    {
        return OperationStrategy::Native;
    }

    if (! facts.copyPairQualified)
    {
        return std::nullopt;
    }

    // R3-2: a destination without object binding qualifies when its atomic-final writer proves the
    // published content; the bridge then removes each source only after that proof matches.
    const bool destinationQualified =
        (facts.destinationExclusiveStage && facts.destinationConditionalPublish && facts.destinationBindingAvailable) || facts.destinationWriterDigestProof;
    if (facts.movePairQualified && facts.sourceBoundDelete && facts.sourceConditionalDelete && facts.sourceBindingAvailable && destinationQualified)
    {
        return OperationStrategy::Managed;
    }

    return OperationStrategy::CopyOnly;
}

bool FileOperations::IsProviderKeepBothDestinationEligible(bool providerHandlesNestedKeepBoth,
                                                           std::wstring_view conflictDestinationPath,
                                                           std::wstring_view selectedDestinationPath) noexcept
{
    return providerHandlesNestedKeepBoth ||
           (! selectedDestinationPath.empty() && NavigationLocation::EqualsNoCase(conflictDestinationPath, selectedDestinationPath));
}

FileOperations::ManagedCleanupAttemptDisposition FileOperations::ClassifyManagedCleanupMutation(const ManagedCleanupMutationFacts& facts) noexcept
{
    if (! facts.outcomeKnown)
    {
        return ManagedCleanupAttemptDisposition::Indeterminate;
    }

    if (facts.mutationCommitted)
    {
        return facts.originalStillPresent ? ManagedCleanupAttemptDisposition::ProviderContractViolation : ManagedCleanupAttemptDisposition::Removed;
    }

    if (! facts.originalStillPresent)
    {
        // Another actor may have removed the already-revalidated exact object before the
        // conditional call committed. Source disposition is still truthfully Removed.
        return ManagedCleanupAttemptDisposition::Removed;
    }

    if (SUCCEEDED(facts.status))
    {
        return ManagedCleanupAttemptDisposition::ProviderContractViolation;
    }

    return ManagedCleanupAttemptDisposition::Retained;
}

bool FileOperations::TryResolveTransferDestinationProviderPath(const TransferPlan& plan, const size_t sourceIndex, std::wstring& destinationOut) noexcept
{
    destinationOut.clear();
    if (sourceIndex >= plan.selectedItems.size() || ! plan.sourceEndpoint.pathIdentity.has_value() || ! plan.destinationEndpoint.pathIdentity.has_value() ||
        plan.destination.providerFolderPath.empty())
    {
        return false;
    }

    if (! plan.explicitMappings.empty())
    {
        const auto mapping = std::ranges::find_if(
            plan.explicitMappings, [sourceIndex](const TransferDestinationMapping& candidate) noexcept { return candidate.sourceIndex == sourceIndex; });
        if (mapping == plan.explicitMappings.end() || mapping->destinationProviderPath.empty())
        {
            return false;
        }
        destinationOut = mapping->destinationProviderPath;
        return true;
    }

    std::wstring sourceLeaf;
    if (! TryGetFileSystemLeafName(plan.sourceEndpoint.pathIdentity.value(), plan.selectedItems[sourceIndex].providerPath, sourceLeaf))
    {
        return false;
    }

    destinationOut = JoinFileSystemPath(plan.destinationEndpoint.pathIdentity.value(), plan.destination.providerFolderPath, sourceLeaf);
    return ! destinationOut.empty();
}

HRESULT FileOperations::QualifyConflictInspectionLocation(const ConflictInspectionLocation& location,
                                                          FileSystemOperation operation,
                                                          IFileSystem* fileSystem,
                                                          std::wstring_view pluginId,
                                                          std::wstring_view instanceContext) noexcept
{
    Debug::Perf::Scope perf(L"FileOps.Inspection.QualifyEndpointUs");
    const auto& endpoint = location.endpoint;
    if (! fileSystem || ! IsQualifiedEndpointValid(endpoint))
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    if (! NavigationLocation::EqualsNoCase(pluginId, endpoint.pluginId) || CanonicalInstanceId(instanceContext) != endpoint.instanceId)
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    const auto& identity = endpoint.pathIdentity.value();
    std::wstring parent;
    std::wstring leaf;
    if (! TryGetFileSystemParentPath(identity, location.providerPath, parent) || ! TryGetFileSystemLeafName(identity, location.providerPath, leaf) ||
        ! EquivalentPath(identity, parent, location.parentPath) || ! EquivalentComponent(identity, leaf, location.itemName))
        return E_INVALIDARG;
    // Query the exact item AND parent: a nested provider root must not be inferred
    // from a plausible path string. Typed route facts never come from diagnostic JSON.
    for (const std::wstring_view path : {std::wstring_view(location.providerPath), std::wstring_view(location.parentPath)})
    {
        const auto query = FileSystemRouteContract::Query(fileSystem, path, operation, pluginId);
        if (query.state != FileSystemRouteContract::QueryState::Available)
            return FAILED(query.status) ? query.status : HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        const auto& live = query.snapshot;
        if (live.availability != FILESYSTEM_ROUTE_AVAILABLE)
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        if (! NavigationLocation::EqualsNoCase(live.providerId, endpoint.pluginId) || live.pathProfileId != endpoint.profileId ||
            live.rootId != endpoint.rootId || ! live.pathIdentity || ! SamePathIdentityContract(live.pathIdentity.value(), identity))
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }
    return S_OK;
}

FileOperations::ConflictPathDisplay FileOperations::ResolveConflictPathDisplay(const FileOperationPlanGroup& plans,
                                                                               FileSystemOperation operation,
                                                                               std::optional<size_t> sourceIndex,
                                                                               std::wstring_view sourcePath,
                                                                               std::wstring_view destinationPath) noexcept
{
    ConflictPathDisplay display;
    if (! sourceIndex.has_value())
        return display;
    // This selects the admitted flattened transfer/delete item, including nested
    // callbacks in that item's namespace. It does not choose the group's first
    // provider or infer provider rules from path text. Rename schedule ordinals
    // and task-wide prompts have no corresponding item here and retain exact paths.
    size_t remaining = sourceIndex.value();
    std::shared_ptr<ConflictInspectionContext> inspection;
    const auto split = [&](const QualifiedEndpoint& endpoint, std::wstring_view path, std::wstring& name, std::wstring& parent, bool destination) noexcept
    {
        if (! endpoint.pathIdentity.has_value() || ! endpoint.pathIdentity->pathTextStableIdentity)
            return;
        const auto& identity = endpoint.pathIdentity.value();
        if (! TryGetFileSystemLeafName(identity, path, name) || ! TryGetFileSystemParentPath(identity, path, parent))
        {
            name.clear();
            parent.clear();
            return;
        }
        if (name.empty() || parent.empty() || ! IsQualifiedEndpointValid(endpoint))
            return;
        if (! inspection)
        {
            inspection              = std::make_shared<ConflictInspectionContext>();
            inspection->operation   = operation;
            inspection->sourceIndex = sourceIndex.value();
        }
        auto& location     = destination ? inspection->destination : inspection->source;
        location           = ConflictInspectionLocation{endpoint, std::wstring(path), parent, name};
        display.inspection = inspection;
    };
    for (const auto& plan : plans)
    {
        if (operation == FILESYSTEM_COPY || operation == FILESYSTEM_MOVE)
        {
            const auto* transfer = std::get_if<TransferPlan>(&plan);
            if (! transfer)
                return {};
            if (remaining < transfer->selectedItems.size())
            {
                split(transfer->sourceEndpoint, sourcePath, display.sourceName, display.sourceParentPath, false);
                split(transfer->destinationEndpoint, destinationPath, display.destinationName, display.destinationParentPath, true);
                return display;
            }
            remaining -= transfer->selectedItems.size();
        }
        else if (operation == FILESYSTEM_DELETE)
        {
            const auto* deletion = std::get_if<DeletePlan>(&plan);
            if (! deletion)
                return {};
            if (remaining < deletion->selectedItems.size())
            {
                split(deletion->endpoint, sourcePath, display.sourceName, display.sourceParentPath, false);
                return display;
            }
            remaining -= deletion->selectedItems.size();
        }
        else
            return {};
    }
    return display;
}

bool FileOperations::IsLocalFileSystemEndpoint(const QualifiedEndpoint& endpoint) noexcept
{
    return IsLocalFileSystemEndpointImpl(endpoint);
}

bool FileOperations::QualifiedEndpointsReferToSameRoot(const QualifiedEndpoint& left, const QualifiedEndpoint& right) noexcept
{
    return QualifiedEndpointsMatchImpl(left, right);
}

bool FileOperations::QualifiedEndpointsHaveSamePathContract(const QualifiedEndpoint& left, const QualifiedEndpoint& right) noexcept
{
    return QualifiedEndpointsMatchImpl(left, right) && left.pathIdentity && right.pathIdentity &&
           SamePathIdentityContract(*left.pathIdentity, *right.pathIdentity);
}

const FileSystemPathIdentity* FileOperations::SelectSharedDisplayPathIdentity(const QualifiedEndpoint& displayOwner,
                                                                              const QualifiedEndpoint& candidate) noexcept
{
    if (! QualifiedEndpointsShareObjectIdentityDomainImpl(displayOwner, candidate) || ! displayOwner.pathIdentity || ! candidate.pathIdentity ||
        ! displayOwner.pathIdentity->pathTextStableIdentity || ! candidate.pathIdentity->pathTextStableIdentity ||
        ! SamePathIdentityContract(displayOwner.pathIdentity.value(), candidate.pathIdentity.value()))
    {
        return nullptr;
    }
    return &displayOwner.pathIdentity.value();
}

bool FileOperations::QualifiedEndpointsShareObjectIdentityDomain(const QualifiedEndpoint& left, const QualifiedEndpoint& right) noexcept
{
    return QualifiedEndpointsShareObjectIdentityDomainImpl(left, right);
}

FileOperations::ObjectBindingResult FileOperations::BindObjectAuthority(IFileSystem* fileSystem,
                                                                        std::wstring_view providerPath,
                                                                        std::wstring_view pathProfileId,
                                                                        FileSystemBindFlags flags) noexcept
{
    Debug::Perf::Scope perf(L"fileops.identity.bind_us");
    perf.SetValue0(static_cast<uint64_t>(providerPath.size()) * sizeof(wchar_t));

    ObjectBindingResult result{};
    const auto finish = [&](ObjectBindingState state, HRESULT status) noexcept -> ObjectBindingResult
    {
        result.state  = state;
        result.status = status;
        perf.SetValue1(static_cast<uint64_t>(state));
        perf.SetHr(status);
        return std::move(result);
    };
    if (fileSystem == nullptr || providerPath.empty() || pathProfileId.empty())
    {
        return finish(ObjectBindingState::ProviderContractViolation, E_INVALIDARG);
    }

    wil::com_ptr_nothrow<IFileSystemObjectBinding> binding;
    const HRESULT queryHr = fileSystem->QueryInterface(__uuidof(IFileSystemObjectBinding), binding.put_void());
    if (queryHr == E_NOINTERFACE)
    {
        return finish(! binding ? ObjectBindingState::Unsupported : ObjectBindingState::ProviderContractViolation,
                      ! binding ? HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) : E_UNEXPECTED);
    }
    if (FAILED(queryHr))
    {
        return finish(ObjectBindingState::Indeterminate, queryHr);
    }
    if (! binding)
    {
        Debug::Error(L"File Operations object-binding provider returned QueryInterface success with a null interface.");
        return finish(ObjectBindingState::ProviderContractViolation, E_UNEXPECTED);
    }

    wil::com_ptr_nothrow<IFileSystemBoundObject> bound;
    const std::wstring path(providerPath);
    const HRESULT bindHr = binding->BindObject(path.c_str(), flags, bound.put());
    if (bindHr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) || bindHr == E_NOTIMPL)
    {
        return finish(ObjectBindingState::Unsupported, HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));
    }
    if (bindHr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || bindHr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND) ||
        bindHr == HRESULT_FROM_WIN32(ERROR_NOT_FOUND))
    {
        return finish(ObjectBindingState::Missing, bindHr);
    }
    if (FAILED(bindHr))
    {
        return finish(ObjectBindingState::Indeterminate, bindHr);
    }
    if (! bound)
    {
        Debug::Error(L"File Operations object-binding provider returned success with a null bound object.");
        return finish(ObjectBindingState::ProviderContractViolation, E_UNEXPECTED);
    }

    ObjectBindingResult captured = CaptureBoundObjectAuthorityImpl(std::move(bound), pathProfileId);
    result.authority             = std::move(captured.authority);
    return finish(captured.state, captured.status);
}

FileOperationArtifacts::IdentityProbe FileOperations::ToArtifactIdentityProbe(const ObjectBindingResult& bound) noexcept
{
    using FileOperationArtifacts::IdentityProbe;
    using FileOperationArtifacts::IdentityProbeOutcome;
    switch (bound.state)
    {
        case ObjectBindingState::Bound: return IdentityProbe{IdentityProbeOutcome::Bound, S_OK, S_OK};
        // The provider opened the object (or has no binding at all) and cannot name it: the identity
        // query is the failing step, so the open is reported as successful.
        case ObjectBindingState::Unsupported: return IdentityProbe{IdentityProbeOutcome::IdentityUnsupported, S_OK, bound.status};
        case ObjectBindingState::Missing:
        case ObjectBindingState::Indeterminate:
        case ObjectBindingState::ProviderContractViolation:
        default: return IdentityProbe{IdentityProbeOutcome::OpenFailed, FAILED(bound.status) ? bound.status : E_UNEXPECTED, S_FALSE};
    }
}

namespace
{
#ifdef ENABLE_TESTS
std::mutex g_openLocationRecorderMutex;
bool g_openLocationRecorderEnabled = false;
std::vector<std::wstring> g_openLocationRecorded;
#endif

// The shell call runs on its own single-threaded apartment: SHOpenFolderAndSelectItems needs one, the
// prompt may be answered on an MTA worker (recursive Change Attributes), and parsing an unreachable
// share must never block the UI thread.
void CALLBACK OpenLocationInFileExplorerCallback(PTP_CALLBACK_INSTANCE /*instance*/, void* rawPath) noexcept
{
    const std::unique_ptr<std::wstring> win32Path(static_cast<std::wstring*>(rawPath));
    if (! win32Path)
    {
        return;
    }
    const auto startedAt      = std::chrono::steady_clock::now();
    const HRESULT apartmentHr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE);
    const auto uninitialize   = wil::scope_exit([&]() noexcept
    {
        if (SUCCEEDED(apartmentHr))
        {
            CoUninitialize();
        }
    });
    HRESULT hr                = apartmentHr;
    if (SUCCEEDED(hr))
    {
        // A fully qualified item ID with no child list opens its parent folder and selects the item.
        PIDLIST_ABSOLUTE rawPidl = nullptr;
        SFGAOF attributes        = 0;
        hr                       = SHParseDisplayName(win32Path->c_str(), nullptr, &rawPidl, 0, &attributes);
        if (FAILED(hr))
        {
            // The item may have vanished since the prompt; open its folder instead when that still parses.
            hr = SHParseDisplayName(std::filesystem::path(*win32Path).parent_path().c_str(), nullptr, &rawPidl, 0, &attributes);
        }
        wil::unique_cotaskmem_ptr<ITEMIDLIST_ABSOLUTE> pidl(reinterpret_cast<ITEMIDLIST_ABSOLUTE*>(rawPidl));
        if (SUCCEEDED(hr) && pidl)
        {
            hr = SHOpenFolderAndSelectItems(pidl.get(), 0, nullptr, 0);
        }
        else if (SUCCEEDED(hr))
        {
            hr = E_FAIL;
        }
    }
    if (FAILED(hr))
    {
        Debug::Warning(L"File Operations could not open '{}' in File Explorer (hr=0x{:08X}).", *win32Path, static_cast<unsigned long>(hr));
    }
    Debug::Perf::Emit(L"fileops.artifact.open_location.shell.us", L"", Debug::Perf::ElapsedUs(startedAt), 0u, 0u, hr);
}
} // namespace

HRESULT FileOperationArtifacts::OpenLocationInFileExplorer(const std::filesystem::path& win32Path) noexcept
{
    Debug::Perf::Scope perf(L"fileops.artifact.open_location.us");
    if (win32Path.empty() || ! win32Path.has_parent_path())
    {
        perf.SetHr(E_INVALIDARG);
        return E_INVALIDARG;
    }
#ifdef ENABLE_TESTS
    {
        std::scoped_lock lock(g_openLocationRecorderMutex);
        if (g_openLocationRecorderEnabled)
        {
            g_openLocationRecorded.push_back(win32Path.native());
            perf.SetHr(S_FALSE);
            return S_OK;
        }
    }
#endif

    std::unique_ptr<std::wstring> request(new (std::nothrow) std::wstring());
    if (! request)
    {
        perf.SetHr(E_OUTOFMEMORY);
        return E_OUTOFMEMORY;
    }
    *request = win32Path.native();
    if (TrySubmitThreadpoolCallback(OpenLocationInFileExplorerCallback, request.get(), nullptr) == FALSE)
    {
        const HRESULT hr = HRESULT_FROM_WIN32(GetLastError());
        Debug::Warning(L"File Operations could not schedule opening '{}' in File Explorer (hr=0x{:08X}).", win32Path.native(), static_cast<unsigned long>(hr));
        perf.SetHr(FAILED(hr) ? hr : E_FAIL);
        return FAILED(hr) ? hr : E_FAIL;
    }
    static_cast<void>(request.release());
    perf.SetHr(S_OK);
    return S_OK;
}

#ifdef ENABLE_TESTS
void FileOperationArtifacts::DebugSetOpenLocationRecorderForTests(const bool enabled) noexcept
{
    std::scoped_lock lock(g_openLocationRecorderMutex);
    g_openLocationRecorderEnabled = enabled;
    g_openLocationRecorded.clear();
}

std::vector<std::wstring> FileOperationArtifacts::DebugTakeRecordedOpenLocationsForTests()
{
    std::scoped_lock lock(g_openLocationRecorderMutex);
    return std::exchange(g_openLocationRecorded, {});
}
#endif

HRESULT FileOperationArtifacts::ProjectProviderObject(IFileSystem* const fileSystem,
                                                      const std::wstring_view providerPath,
                                                      const std::wstring_view pluginId,
                                                      const std::wstring_view instanceContext,
                                                      Projection& out) noexcept
{
    out = {};
    Candidate candidate{};
    const HRESULT captureHr = CaptureProviderObjectCandidate(fileSystem, providerPath, pluginId, instanceContext, candidate);
    if (captureHr != S_OK)
    {
        return captureHr;
    }
    out = ProjectCandidate(candidate);
    return out.classification == Classification::Ordinary ? S_FALSE : S_OK;
}

HRESULT FileOperationArtifacts::CaptureProviderObjectCandidate(IFileSystem* const fileSystem,
                                                               const std::wstring_view providerPath,
                                                               const std::wstring_view pluginId,
                                                               const std::wstring_view instanceContext,
                                                               Candidate& out) noexcept
{
    out = {};
    if (providerPath.empty())
    {
        return E_INVALIDARG;
    }

    const std::wstring canonicalInstance = CanonicalInstanceId(instanceContext);
    const bool possibleName              = HasPossibleArtifactName(std::filesystem::path(std::wstring(providerPath)).filename().native());
    const auto possibleFallback          = [&]() noexcept -> HRESULT
    {
        if (! possibleName)
        {
            return S_FALSE;
        }
        out.endpoint.pluginId   = std::wstring(pluginId);
        out.endpoint.instanceId = canonicalInstance;
        out.pathIdentity        = FileSystemPathIdentity{
            .pathTextStableIdentity = false,
            .componentComparison    = FileSystemPathComponentComparison::OrdinalCaseSensitive,
        };
        out.path       = std::wstring(providerPath);
        out.probeState = ProbeState::Indeterminate;
        return S_OK;
    };

    if (fileSystem == nullptr || pluginId.empty())
    {
        return possibleFallback();
    }
    wil::com_ptr_nothrow<IFileSystem> retainedFileSystem       = fileSystem;
    const std::optional<FileSystemCapabilitiesV2> capabilities = TryGetCapabilities(retainedFileSystem.get(), providerPath, FILESYSTEM_RENAME, pluginId);
    if (! capabilities.has_value() || ! HasStablePathIdentity(capabilities.value()))
    {
        return possibleFallback();
    }

    out = Candidate{
        .endpoint =
            Endpoint{
                .pluginId   = std::wstring(pluginId),
                .instanceId = canonicalInstance,
                .profileId  = capabilities->pathProfileId,
                .rootId     = capabilities->rootId,
            },
        .pathIdentity = capabilities->pathIdentity.value(),
        .path         = std::wstring(providerPath),
        .probeState   = ProbeState::Indeterminate,
    };
    if (ClassifyCandidate(out).classification == Classification::Ordinary)
    {
        out = {};
        return S_FALSE;
    }

    FileOperations::ObjectBindingResult bound = FileOperations::BindObjectAuthority(
        fileSystem, providerPath, capabilities->pathProfileId, static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA));
    Debug::Perf::EmitValue(L"fileops.artifact.capture.bind_count", 1u, bound.status);
    if (bound.state == FileOperations::ObjectBindingState::Missing)
    {
        out = {};
        return S_FALSE;
    }
    out.identityProbe = FileOperations::ToArtifactIdentityProbe(bound);
    if (bound.state == FileOperations::ObjectBindingState::Bound)
    {
        out.probeState      = ProbeState::Present;
        out.currentIdentity = Identity{
            .objectId      = std::move(bound.authority.identity.objectId),
            .revisionId    = std::move(bound.authority.identity.revisionId),
            .pathProfileId = std::move(bound.authority.identity.pathProfileId),
            .kind          = bound.authority.kind,
        };
    }
    return S_OK;
}

HRESULT FileOperationArtifacts::RevalidateProviderTouchGuard(IFileSystem* const fileSystem,
                                                             const std::wstring_view pluginId,
                                                             const std::wstring_view instanceContext,
                                                             const TouchGuardReceipt& receipt,
                                                             const std::span<const std::filesystem::path> providerPaths) noexcept
{
    Debug::Perf::Scope perf(L"fileops.artifact.touch.direct_revalidate.us");
    perf.SetValue1(static_cast<uint64_t>(providerPaths.size()));
    const auto finish = [&](const HRESULT status, const size_t guardedCount = 0u) noexcept -> HRESULT
    {
        perf.SetValue0(static_cast<uint64_t>(guardedCount));
        perf.SetHr(status);
        return status;
    };
    if (fileSystem == nullptr || pluginId.empty())
    {
        return finish(E_INVALIDARG);
    }
    if (receipt.items.empty() || providerPaths.empty())
    {
        return finish(S_OK);
    }

    TouchGuardReceipt subset;
    subset.items.reserve(std::min(receipt.items.size(), providerPaths.size()));
    for (const TouchGuardItem& accepted : receipt.items)
    {
        const bool selected = std::ranges::any_of(providerPaths, [&](const std::filesystem::path& path) noexcept {
            return EquivalentPath(accepted.pathIdentity, accepted.path.native(), path.native());
        });
        if (selected)
        {
            subset.items.push_back(accepted);
        }
    }
    if (subset.items.empty())
    {
        return finish(S_OK);
    }

    std::vector<Candidate> current;
    current.reserve(subset.items.size());
    for (const TouchGuardItem& accepted : subset.items)
    {
        Candidate candidate{};
        const HRESULT captureHr = CaptureProviderObjectCandidate(fileSystem, accepted.path.native(), pluginId, instanceContext, candidate);
        if (captureHr != S_OK)
        {
            return finish(FAILED(captureHr) ? captureHr : HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH), subset.items.size());
        }
        current.push_back(std::move(candidate));
    }
    return finish(RevalidateTouchGuard(subset, current), subset.items.size());
}

HRESULT FileOperationArtifacts::ProjectProviderChildObject(IFileSystem* const fileSystem,
                                                           const std::wstring_view providerFolderPath,
                                                           const std::wstring_view childLeaf,
                                                           const std::wstring_view pluginId,
                                                           const std::wstring_view instanceContext,
                                                           Projection& out) noexcept
{
    out = {};
    if (childLeaf.empty())
    {
        return E_INVALIDARG;
    }

    std::wstring childPath;
    if (fileSystem != nullptr && ! providerFolderPath.empty() && ! pluginId.empty())
    {
        wil::com_ptr_nothrow<IFileSystem> retainedFileSystem = fileSystem;
        const std::optional<FileSystemCapabilitiesV2> folderCapabilities =
            TryGetCapabilities(retainedFileSystem.get(), providerFolderPath, FILESYSTEM_RENAME, pluginId);
        if (folderCapabilities.has_value() && HasStablePathIdentity(folderCapabilities.value()))
        {
            childPath = JoinFileSystemPath(folderCapabilities->pathIdentity.value(), providerFolderPath, childLeaf);
        }
    }
    if (childPath.empty())
    {
        childPath = (std::filesystem::path(std::wstring(providerFolderPath)) / std::wstring(childLeaf)).native();
    }
    return ProjectProviderObject(fileSystem, childPath, pluginId, instanceContext, out);
}

FileOperations::ObjectBindingResult FileOperations::CaptureReturnedObjectAuthority(wil::com_ptr<IFileSystemBoundObject> bound,
                                                                                   std::wstring_view pathProfileId) noexcept
{
    return CaptureBoundObjectAuthorityImpl(std::move(bound), pathProfileId);
}

FileOperations::ObjectRevalidationResult FileOperations::RevalidateObjectAuthority(IFileSystem* fileSystem,
                                                                                   std::wstring_view providerPath,
                                                                                   std::wstring_view pathProfileId,
                                                                                   FileSystemBindFlags flags,
                                                                                   const BoundObjectAuthority& expected) noexcept
{
    Debug::Perf::Scope perf(L"fileops.identity.revalidate_us");
    perf.SetValue0(static_cast<uint64_t>(providerPath.size()) * sizeof(wchar_t));

    ObjectRevalidationResult result{};
    const auto finish = [&](ObjectRevalidationState state, HRESULT status) noexcept -> ObjectRevalidationResult
    {
        result.state  = state;
        result.status = status;
        perf.SetValue1(static_cast<uint64_t>(state));
        perf.SetHr(status);
        return std::move(result);
    };
    if (! expected.boundObject || expected.identity.objectId.empty())
    {
        return finish(ObjectRevalidationState::ProviderContractViolation, E_INVALIDARG);
    }

    ObjectBindingResult rebound = BindObjectAuthority(fileSystem, providerPath, pathProfileId, flags);
    switch (rebound.state)
    {
        case ObjectBindingState::Unsupported: return finish(ObjectRevalidationState::Unsupported, rebound.status);
        case ObjectBindingState::Missing: return finish(ObjectRevalidationState::Missing, rebound.status);
        case ObjectBindingState::Indeterminate: return finish(ObjectRevalidationState::Indeterminate, rebound.status);
        case ObjectBindingState::ProviderContractViolation: return finish(ObjectRevalidationState::ProviderContractViolation, rebound.status);
        case ObjectBindingState::Bound: break;
    }

    result.current       = std::move(rebound.authority);
    bool sameObject      = false;
    bool sameRevision    = false;
    const HRESULT sameHr = CrossCheckBoundObjectIdentity(expected, result.current, sameObject, sameRevision);
    if (FAILED(sameHr))
    {
        return finish(sameHr == HRESULT_FROM_WIN32(ERROR_INVALID_DATA) || sameHr == E_INVALIDARG ? ObjectRevalidationState::ProviderContractViolation
                                                                                                 : ObjectRevalidationState::Indeterminate,
                      sameHr);
    }
    return finish(sameObject && sameRevision && expected.kind == result.current.kind ? ObjectRevalidationState::Same : ObjectRevalidationState::Changed, S_OK);
}

FileOperations::LocalDirectoryAncestryProbeResult FileOperations::ProbeLocalDirectoryTransferAncestry(std::wstring_view sourcePath,
                                                                                                      std::wstring_view destinationPath,
                                                                                                      const FileSystemPathIdentity& pathIdentity,
                                                                                                      const std::function<bool()>& cancelled) noexcept
{
    Debug::Perf::Scope perf(L"FileOps.Transfer.InsideSourceProbeUs");
    uint64_t lookups         = 0u;
    uint64_t candidateProbes = 0u;
    HRESULT result           = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    const auto measured      = wil::scope_exit([&]() noexcept
    {
        perf.SetValue0(lookups);
        perf.SetValue1(candidateProbes);
        perf.SetHr(result);
    });
    const auto finish        = [&](HRESULT hr, bool destinationInsideSource = false) noexcept -> LocalDirectoryAncestryProbeResult
    {
        result = hr;
        return {.status = hr, .destinationInsideSource = destinationInsideSource};
    };
    if (! Common::Paths::IsSupportedLocalFileOperationPath(sourcePath) || ! Common::Paths::IsSupportedLocalFileOperationPath(destinationPath))
        return finish(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));
    if (cancelled())
        return finish(HRESULT_FROM_WIN32(ERROR_CANCELLED));
    const std::wstring extendedSource = Common::Paths::ToExtendedWin32Path(sourcePath);
    const DWORD sourceAttributes      = GetFileAttributesW(extendedSource.c_str());
    const DWORD sourceError           = sourceAttributes == INVALID_FILE_ATTRIBUTES ? GetLastError() : ERROR_SUCCESS;
    ++lookups;
    if (sourceAttributes == INVALID_FILE_ATTRIBUTES)
        return finish(HRESULT_FROM_WIN32(sourceError));
    if ((sourceAttributes & FILE_ATTRIBUTE_DIRECTORY) == 0u)
        return finish(HRESULT_FROM_WIN32(ERROR_DIRECTORY));
    std::wstring destinationFolder;
    const std::wstring extendedDestination = Common::Paths::ToExtendedWin32Path(destinationPath);
    const DWORD destinationAttributes      = GetFileAttributesW(extendedDestination.c_str());
    ++lookups;
    if (destinationAttributes != INVALID_FILE_ATTRIBUTES && (destinationAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0u &&
        (destinationAttributes & FILE_ATTRIBUTE_REPARSE_POINT) == 0u)
        destinationFolder = destinationPath;
    else if (! TryGetFileSystemParentPath(pathIdentity, destinationPath, destinationFolder))
        return finish(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));
    // A missing destination leaf or parent still has an existing ancestor. Probe there before
    // ensureResolvedDestinationParent creates any part of the requested destination tree.
    bool foundParent = false;
    for (size_t depth = 0u; depth < 1024u && ! destinationFolder.empty(); ++depth)
    {
        if (cancelled())
            return finish(HRESULT_FROM_WIN32(ERROR_CANCELLED));
        const std::wstring extendedFolder = Common::Paths::ToExtendedWin32Path(destinationFolder);
        const DWORD attributes            = GetFileAttributesW(extendedFolder.c_str());
        ++lookups;
        if (attributes != INVALID_FILE_ATTRIBUTES)
        {
            if ((attributes & FILE_ATTRIBUTE_DIRECTORY) == 0u)
                return finish(HRESULT_FROM_WIN32(ERROR_DIRECTORY));
            foundParent = true;
            break;
        }
        const DWORD error = GetLastError();
        if (error != ERROR_FILE_NOT_FOUND && error != ERROR_PATH_NOT_FOUND)
            return finish(HRESULT_FROM_WIN32(error));
        std::wstring parent;
        if (! TryGetFileSystemParentPath(pathIdentity, destinationFolder, parent) || parent.empty() || EquivalentPath(pathIdentity, parent, destinationFolder))
            break;
        destinationFolder = std::move(parent);
    }
    if (! foundParent)
        return finish(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));

    const Common::Paths::UniqueSiblingFileOptions options{.prefix             = L"inside-source-check.",
                                                          .suffix             = L".rs-tmp",
                                                          .desiredAccess      = DELETE,
                                                          .shareMode          = FILE_SHARE_READ | FILE_SHARE_WRITE,
                                                          .flagsAndAttributes = FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_TEMPORARY | FILE_FLAG_DELETE_ON_CLOSE};
    wil::unique_hfile marker;
    std::wstring markerPath;
    const HRESULT createHr = Common::Paths::CreateUniqueFileInDirectory(Common::Paths::ToExtendedWin32Path(destinationFolder), options, markerPath, marker);
    if (FAILED(createHr))
        return finish(createHr);
    const auto markerLeaf = std::filesystem::path(markerPath).filename().native();
    const DWORD control   = GetFileAttributesW(markerPath.c_str());
    ++lookups;
    if (control == INVALID_FILE_ATTRIBUTES)
        return finish(HRESULT_FROM_WIN32(GetLastError()));

    std::vector<std::wstring> belowReversed;
    std::wstring candidate = destinationFolder;
    for (size_t depth = 0u; depth < 1024u; ++depth)
    {
        if (cancelled())
            return finish(HRESULT_FROM_WIN32(ERROR_CANCELLED));
        std::filesystem::path throughSource(Common::Paths::ToExtendedWin32Path(sourcePath));
        for (auto part = belowReversed.rbegin(); part != belowReversed.rend(); ++part)
            throughSource /= *part;
        const std::filesystem::path markerThroughSource = throughSource / markerLeaf;
        const DWORD markerAttributes                    = GetFileAttributesW(markerThroughSource.c_str());
        const DWORD probeError                          = markerAttributes == INVALID_FILE_ATTRIBUTES ? GetLastError() : ERROR_SUCCESS;
        ++lookups;
        ++candidateProbes;
        bool traversable = true;
        // The selected source itself may be an alias. Only interior reparses are excluded:
        // the non-follow transfer skips those entries rather than entering their targets.
        // Ordinary outside candidates need one marker lookup. Only a found marker or an
        // inconclusive lookup needs the more expensive non-follow interior validation.
        if (markerAttributes != INVALID_FILE_ATTRIBUTES || (probeError != ERROR_FILE_NOT_FOUND && probeError != ERROR_PATH_NOT_FOUND))
        {
            throughSource = Common::Paths::ToExtendedWin32Path(sourcePath);
            for (auto part = belowReversed.rbegin(); part != belowReversed.rend(); ++part)
            {
                if (cancelled())
                    return finish(HRESULT_FROM_WIN32(ERROR_CANCELLED));
                throughSource /= *part;
                const DWORD attributes = GetFileAttributesW(throughSource.c_str());
                ++lookups;
                if (attributes == INVALID_FILE_ATTRIBUTES)
                {
                    const DWORD error = GetLastError();
                    return finish(HRESULT_FROM_WIN32(error));
                }
                if ((attributes & FILE_ATTRIBUTE_REPARSE_POINT) != 0u)
                {
                    traversable = false;
                    break;
                }
                if ((attributes & FILE_ATTRIBUTE_DIRECTORY) == 0u)
                    return finish(HRESULT_FROM_WIN32(ERROR_DIRECTORY));
            }
            if (traversable && markerAttributes != INVALID_FILE_ATTRIBUTES)
                return finish(HRESULT_FROM_WIN32(ERROR_INVALID_NAME), true);
            if (traversable)
                return finish(HRESULT_FROM_WIN32(probeError));
        }
        std::wstring parent;
        if (! TryGetFileSystemParentPath(pathIdentity, candidate, parent) || parent.empty() || EquivalentPath(pathIdentity, candidate, parent))
        {
            if (cancelled())
                return finish(HRESULT_FROM_WIN32(ERROR_CANCELLED));
            // The held marker denies file deletion/rename. Re-read its original control
            // path as well: a moved/disappeared ancestor cannot turn absence into proof.
            const DWORD finalControl = GetFileAttributesW(markerPath.c_str());
            const DWORD finalError   = finalControl == INVALID_FILE_ATTRIBUTES ? GetLastError() : ERROR_SUCCESS;
            ++lookups;
            return finish(finalControl == INVALID_FILE_ATTRIBUTES ? HRESULT_FROM_WIN32(finalError) : S_OK);
        }
        std::wstring leaf;
        if (! TryGetFileSystemLeafName(pathIdentity, candidate, leaf) || leaf.empty())
            return finish(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));
        belowReversed.push_back(std::move(leaf));
        candidate = std::move(parent);
    }
    return finish(HRESULT_FROM_WIN32(ERROR_FILENAME_EXCED_RANGE));
}

FileOperations::TransferMutationGuard FileOperations::PrepareTransferMutationGuard(IFileSystem* sourceFileSystem,
                                                                                   IFileSystem* destinationFileSystem,
                                                                                   const QualifiedEndpoint& sourceEndpoint,
                                                                                   const QualifiedEndpoint& destinationEndpoint,
                                                                                   TransferIntent intent,
                                                                                   std::wstring_view sourcePath,
                                                                                   std::wstring_view destinationPath) noexcept
{
    Debug::Perf::Scope perf(L"fileops.identity.guard_us");
    perf.SetValue0(static_cast<uint64_t>(sourcePath.size() + destinationPath.size()) * sizeof(wchar_t));

    TransferMutationGuard guard{};
    const auto finish = [&](TransferSafetyState state, HRESULT status) noexcept -> TransferMutationGuard
    {
        guard.state  = state;
        guard.status = status;
        perf.SetValue1(static_cast<uint64_t>(state));
        perf.SetHr(status);
        return std::move(guard);
    };
    if (sourceFileSystem == nullptr || sourcePath.empty() || destinationPath.empty() || ! IsQualifiedEndpointValid(sourceEndpoint) ||
        ! IsQualifiedEndpointValid(destinationEndpoint))
    {
        return finish(TransferSafetyState::ProviderContractViolation, E_INVALIDARG);
    }
    if (destinationFileSystem == nullptr)
    {
        destinationFileSystem = sourceFileSystem;
    }

    const bool sameRoot                 = QualifiedEndpointsMatchImpl(sourceEndpoint, destinationEndpoint);
    const bool sameObjectIdentityDomain = QualifiedEndpointsShareObjectIdentityDomainImpl(sourceEndpoint, destinationEndpoint);
    if (sameRoot)
    {
        guard.samePathText = EquivalentPath(sourceEndpoint.pathIdentity.value(), sourcePath, destinationPath);
        if (IsStrictDescendantPath(sourceEndpoint.pathIdentity.value(), sourcePath, destinationPath))
        {
            return finish(TransferSafetyState::DestinationInsideSource, HRESULT_FROM_WIN32(ERROR_INVALID_NAME));
        }
    }

    constexpr FileSystemBindFlags bindFlags = static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA);
    const auto bindingFailure               = [](ObjectBindingState state, TransferSafetyState missingState) noexcept -> TransferSafetyState
    {
        switch (state)
        {
            case ObjectBindingState::Missing: return missingState;
            case ObjectBindingState::Unsupported: return TransferSafetyState::Unsupported;
            case ObjectBindingState::ProviderContractViolation: return TransferSafetyState::ProviderContractViolation;
            case ObjectBindingState::Indeterminate: return TransferSafetyState::Indeterminate;
            case ObjectBindingState::Bound: break;
        }
        return TransferSafetyState::Indeterminate;
    };
    const auto sameObject = [](const BoundObjectAuthority& left, const BoundObjectAuthority& right, BOOL& same) noexcept -> HRESULT
    {
        same              = FALSE;
        bool snapshotSame = false;
        bool sameRevision = false;
        const HRESULT hr  = CrossCheckBoundObjectIdentity(left, right, snapshotSame, sameRevision);
        same              = SUCCEEDED(hr) && snapshotSame ? TRUE : FALSE;
        return hr;
    };

    ObjectBindingResult source = BindObjectAuthority(sourceFileSystem, sourcePath, sourceEndpoint.profileId, bindFlags);
    if (source.state != ObjectBindingState::Bound)
    {
        return finish(bindingFailure(source.state, TransferSafetyState::SourceMissing), source.status);
    }
    guard.source = std::move(source.authority);

    ObjectBindingResult destination = BindObjectAuthority(destinationFileSystem, destinationPath, destinationEndpoint.profileId, bindFlags);
    if (destination.state == ObjectBindingState::Bound)
    {
        // The final destination is a collision object, not part of the traversal ancestry.
        // Retain a no-follow authority for links so the typed conflict surface can offer only
        // link-safe actions. Links encountered while walking destination ancestors remain a
        // hard AncestryLink stop below.
        if (sameObjectIdentityDomain)
        {
            BOOL same            = FALSE;
            const HRESULT sameHr = sameObject(guard.source, destination.authority, same);
            if (FAILED(sameHr))
            {
                return finish(sameHr == HRESULT_FROM_WIN32(ERROR_INVALID_DATA) || sameHr == E_INVALIDARG ? TransferSafetyState::ProviderContractViolation
                                                                                                         : TransferSafetyState::Indeterminate,
                              sameHr);
            }
            if (same != FALSE)
            {
                return finish(TransferSafetyState::SameObject, HRESULT_FROM_WIN32(ERROR_INVALID_NAME));
            }
        }
        guard.destination = RetainedPathAuthority{
            .providerPath = std::wstring(destinationPath),
            .authority    = std::move(destination.authority),
        };
    }
    else if (destination.state == ObjectBindingState::Missing)
    {
        guard.destinationWasMissing = true;
    }
    else
    {
        guard.destinationIdentityUnsupported = destination.state == ObjectBindingState::Unsupported;
        return finish(bindingFailure(destination.state, TransferSafetyState::DestinationChanged), destination.status);
    }

    if (sameObjectIdentityDomain && intent == TransferIntent::Move)
    {
        std::wstring sourceParent;
        std::wstring destinationParent;
        if (! TryGetFileSystemParentPath(sourceEndpoint.pathIdentity.value(), sourcePath, sourceParent) ||
            ! TryGetFileSystemParentPath(destinationEndpoint.pathIdentity.value(), destinationPath, destinationParent))
        {
            return finish(TransferSafetyState::Unsupported, HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));
        }

        ObjectBindingResult boundSourceParent      = BindObjectAuthority(sourceFileSystem, sourceParent, sourceEndpoint.profileId, bindFlags);
        ObjectBindingResult boundDestinationParent = BindObjectAuthority(destinationFileSystem, destinationParent, destinationEndpoint.profileId, bindFlags);
        if (boundSourceParent.state != ObjectBindingState::Bound)
        {
            return finish(bindingFailure(boundSourceParent.state, TransferSafetyState::SourceChanged), boundSourceParent.status);
        }
        if (boundSourceParent.authority.kind == FILESYSTEM_BOUND_LINK)
        {
            return finish(TransferSafetyState::AncestryLink, HRESULT_FROM_WIN32(ERROR_REPARSE_TAG_INVALID));
        }

        guard.sourceParent = RetainedPathAuthority{
            .providerPath = sourceParent,
            .authority    = std::move(boundSourceParent.authority),
        };

        if (boundDestinationParent.state == ObjectBindingState::Bound)
        {
            if (boundDestinationParent.authority.kind == FILESYSTEM_BOUND_LINK)
            {
                return finish(TransferSafetyState::AncestryLink, HRESULT_FROM_WIN32(ERROR_REPARSE_TAG_INVALID));
            }

            BOOL same            = FALSE;
            const HRESULT sameHr = sameObject(guard.sourceParent->authority, boundDestinationParent.authority, same);
            if (FAILED(sameHr))
            {
                return finish(sameHr == HRESULT_FROM_WIN32(ERROR_INVALID_DATA) || sameHr == E_INVALIDARG ? TransferSafetyState::ProviderContractViolation
                                                                                                         : TransferSafetyState::Indeterminate,
                              sameHr);
            }
            if (same != FALSE)
            {
                return finish(TransferSafetyState::SameFolderMove, HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS));
            }
        }
        else if (boundDestinationParent.state != ObjectBindingState::Missing)
        {
            return finish(bindingFailure(boundDestinationParent.state, TransferSafetyState::DestinationChanged), boundDestinationParent.status);
        }
    }

    if (sameObjectIdentityDomain)
    {
        const bool sourceIsDirectory = guard.source.kind == FILESYSTEM_BOUND_DIRECTORY;
        std::wstring current;
        if (! TryGetFileSystemParentPath(destinationEndpoint.pathIdentity.value(), destinationPath, current))
        {
            return finish(TransferSafetyState::Unsupported, HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));
        }
        for (size_t depth = 0u; ! current.empty() && depth < 1024u; ++depth)
        {
            ObjectBindingResult ancestor = BindObjectAuthority(destinationFileSystem, current, destinationEndpoint.profileId, bindFlags);
            if (ancestor.state == ObjectBindingState::Bound)
            {
                if (ancestor.authority.kind == FILESYSTEM_BOUND_LINK)
                {
                    return finish(TransferSafetyState::AncestryLink, HRESULT_FROM_WIN32(ERROR_REPARSE_TAG_INVALID));
                }
                if (sourceIsDirectory)
                {
                    BOOL same            = FALSE;
                    const HRESULT sameHr = sameObject(guard.source, ancestor.authority, same);
                    if (FAILED(sameHr))
                    {
                        return finish(sameHr == HRESULT_FROM_WIN32(ERROR_INVALID_DATA) || sameHr == E_INVALIDARG
                                          ? TransferSafetyState::ProviderContractViolation
                                          : TransferSafetyState::Indeterminate,
                                      sameHr);
                    }
                    if (same != FALSE)
                    {
                        return finish(TransferSafetyState::DestinationInsideSource, HRESULT_FROM_WIN32(ERROR_INVALID_NAME));
                    }
                }
                guard.destinationAncestors.emplace_back(RetainedPathAuthority{
                    .providerPath = current,
                    .authority    = std::move(ancestor.authority),
                });
            }
            else if (ancestor.state != ObjectBindingState::Missing)
            {
                return finish(bindingFailure(ancestor.state, TransferSafetyState::DestinationChanged), ancestor.status);
            }

            std::wstring parent;
            if (! TryGetFileSystemParentPath(destinationEndpoint.pathIdentity.value(), current, parent) ||
                EquivalentPath(destinationEndpoint.pathIdentity.value(), parent, current))
            {
                current.clear();
                break;
            }
            current = std::move(parent);
        }
        if (! current.empty())
        {
            return finish(TransferSafetyState::Unsupported, HRESULT_FROM_WIN32(ERROR_FILENAME_EXCED_RANGE));
        }
    }

    return finish(TransferSafetyState::Ready, S_OK);
}

FileOperations::TransferSafetyState FileOperations::RevalidateTransferMutationGuard(IFileSystem* sourceFileSystem,
                                                                                    IFileSystem* destinationFileSystem,
                                                                                    const QualifiedEndpoint& sourceEndpoint,
                                                                                    const QualifiedEndpoint& destinationEndpoint,
                                                                                    TransferIntent intent,
                                                                                    std::wstring_view sourcePath,
                                                                                    std::wstring_view destinationPath,
                                                                                    const TransferMutationGuard& guard,
                                                                                    HRESULT& status,
                                                                                    bool allowMissingDestinationDirectoryMerge) noexcept
{
    Debug::Perf::Scope perf(L"fileops.identity.guard_revalidate_us");
    status            = E_UNEXPECTED;
    const auto finish = [&](TransferSafetyState state, HRESULT hr) noexcept -> TransferSafetyState
    {
        status = hr;
        perf.SetValue0(static_cast<uint64_t>(state));
        perf.SetHr(hr);
        return state;
    };
    if (guard.state != TransferSafetyState::Ready || ! guard.source.boundObject || sourceFileSystem == nullptr)
    {
        return finish(TransferSafetyState::ProviderContractViolation, E_INVALIDARG);
    }
    if (destinationFileSystem == nullptr)
    {
        destinationFileSystem = sourceFileSystem;
    }
    constexpr FileSystemBindFlags bindFlags = static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA);
    const auto revalidationFailure          = [](ObjectRevalidationState state, bool source) noexcept -> TransferSafetyState
    {
        switch (state)
        {
            case ObjectRevalidationState::Changed:
            case ObjectRevalidationState::Missing: return source ? TransferSafetyState::SourceChanged : TransferSafetyState::DestinationChanged;
            case ObjectRevalidationState::Unsupported: return TransferSafetyState::Unsupported;
            case ObjectRevalidationState::ProviderContractViolation: return TransferSafetyState::ProviderContractViolation;
            case ObjectRevalidationState::Indeterminate: return TransferSafetyState::Indeterminate;
            case ObjectRevalidationState::Same: break;
        }
        return TransferSafetyState::Indeterminate;
    };
    const auto revalidationFailureStatus = [](const ObjectRevalidationResult& result) noexcept -> HRESULT
    { return FAILED(result.status) ? result.status : HRESULT_FROM_WIN32(ERROR_RETRY); };

    ObjectRevalidationResult source = RevalidateObjectAuthority(sourceFileSystem, sourcePath, sourceEndpoint.profileId, bindFlags, guard.source);
    if (source.state != ObjectRevalidationState::Same)
    {
        return finish(revalidationFailure(source.state, true), revalidationFailureStatus(source));
    }
    if (guard.sourceParent.has_value())
    {
        ObjectRevalidationResult parent =
            RevalidateObjectAuthority(sourceFileSystem, guard.sourceParent->providerPath, sourceEndpoint.profileId, bindFlags, guard.sourceParent->authority);
        if (parent.state != ObjectRevalidationState::Same)
        {
            return finish(revalidationFailure(parent.state, true), revalidationFailureStatus(parent));
        }
    }
    if (guard.destination.has_value())
    {
        ObjectRevalidationResult destination =
            RevalidateObjectAuthority(destinationFileSystem, destinationPath, destinationEndpoint.profileId, bindFlags, guard.destination->authority);
        if (destination.state != ObjectRevalidationState::Same)
        {
            return finish(revalidationFailure(destination.state, false), revalidationFailureStatus(destination));
        }
    }
    for (const RetainedPathAuthority& ancestor : guard.destinationAncestors)
    {
        ObjectRevalidationResult current =
            RevalidateObjectAuthority(destinationFileSystem, ancestor.providerPath, destinationEndpoint.profileId, bindFlags, ancestor.authority);
        if (current.state != ObjectRevalidationState::Same)
        {
            return finish(revalidationFailure(current.state, false), revalidationFailureStatus(current));
        }
    }

    TransferMutationGuard current =
        PrepareTransferMutationGuard(sourceFileSystem, destinationFileSystem, sourceEndpoint, destinationEndpoint, intent, sourcePath, destinationPath);
    if (current.state != TransferSafetyState::Ready)
    {
        return finish(current.state, current.status);
    }
    if (guard.destinationWasMissing && ! current.destinationWasMissing)
    {
        // A resolved DirectoryShell is an idempotent folder-merge instruction. Another item in
        // the same plan may have created that ordinary directory while ensuring its parent.
        // This exception never admits a link or a non-directory and never applies to a file
        // publication, so external destination replacement remains fail-closed everywhere else.
        if (allowMissingDestinationDirectoryMerge && current.destination.has_value() && current.destination->authority.kind == FILESYSTEM_BOUND_DIRECTORY)
        {
            return finish(TransferSafetyState::Ready, S_OK);
        }
        return finish(TransferSafetyState::DestinationChanged, HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS));
    }
    return finish(TransferSafetyState::Ready, S_OK);
}

#ifdef ENABLE_TESTS
FileOperations::ObjectBindingResult FileOperations::ValidateSuccessfulBoundObjectForSelfTest(IFileSystemBoundObject* bound,
                                                                                             std::wstring_view pathProfileId) noexcept
{
    wil::com_ptr_nothrow<IFileSystemBoundObject> retained;
    retained = bound;
    return CaptureReturnedObjectAuthority(std::move(retained), pathProfileId);
}

bool FileOperations::TryQualifyEndpointForSelfTest(const wil::com_ptr<IFileSystem>& fileSystem,
                                                   std::wstring_view providerPath,
                                                   FileSystemOperation operation,
                                                   std::wstring_view pluginId,
                                                   std::wstring_view instanceId,
                                                   QualifiedEndpoint& endpoint) noexcept
{
    endpoint = {};
    if (pluginId.empty() || instanceId.empty())
    {
        return false;
    }
    const std::optional<FileSystemCapabilitiesV2> capabilities = TryGetCapabilities(fileSystem.get(), providerPath, operation, pluginId);
    if (! capabilities.has_value() || ! HasStablePathIdentity(capabilities.value()))
    {
        return false;
    }
    endpoint = QualifiedEndpoint{
        .pluginId                            = std::wstring(pluginId),
        .instanceId                          = std::wstring(instanceId),
        .profileId                           = capabilities->pathProfileId,
        .rootId                              = capabilities->rootId,
        .pathIdentity                        = capabilities->pathIdentity,
        .verificationHostReadback            = capabilities->verificationHostReadback,
        .verificationProviderBlake3Proof     = capabilities->verificationProviderBlake3Proof,
        .verificationWriterDigestProof       = capabilities->verificationWriterDigestProof,
        .verificationCapabilityCheckDeferred = capabilities->verificationCapabilityCheckDeferred,
        .cancellationAbort                   = capabilities->cancellationAbort,
        .cancellationDeadline                = capabilities->cancellationDeadline,
        .cancellationRouteClass              = capabilities->cancellationRouteClass,
        .providerWatchdogTimeoutMs           = capabilities->providerWatchdogTimeoutMs,
    };
    return IsQualifiedEndpointValid(endpoint);
}

bool CanCrossFileSystemCopyMoveForSelfTest(const wil::com_ptr<IFileSystem>& sourceFileSystem,
                                           std::wstring_view sourceProviderPath,
                                           std::wstring_view sourcePluginId,
                                           const wil::com_ptr<IFileSystem>& destinationFileSystem,
                                           std::wstring_view destinationProviderPath,
                                           std::wstring_view destinationPluginId,
                                           FileSystemOperation operation) noexcept
{
    return CanCrossFileSystemCopyMove(
        sourceFileSystem.get(), sourceProviderPath, sourcePluginId, destinationFileSystem.get(), destinationProviderPath, destinationPluginId, operation);
}
#endif

bool CanSameFileSystemOperation(const wil::com_ptr<IFileSystem>& fileSystem,
                                std::wstring_view providerPath,
                                FileSystemOperation operation,
                                std::wstring_view pluginId,
                                FileSystemFlags flags) noexcept
{
    return CanSameFileSystemOperationFromCapabilities(fileSystem.get(), providerPath, operation, pluginId, flags);
}

void FolderWindow::FileOperationStateDeleter::operator()(FileOperationState* state) const noexcept
{
    std::default_delete<FileOperationState>{}(state);
}

FolderWindow::FileOperationPromptDispatchScope::FileOperationPromptDispatchScope(FolderWindow& owner) noexcept : _owner(owner)
{
    ++_owner._fileOperationPromptDispatchDepth;
}

FolderWindow::FileOperationPromptDispatchScope::~FileOperationPromptDispatchScope() noexcept
{
    --_owner._fileOperationPromptDispatchDepth;
    if (_owner._fileOperationPromptDispatchDepth == 0u && _owner._fileOperationResetDeferred)
    {
        _owner._fileOperationResetDeferred = false;
        _owner._fileOperations.reset();
    }
}

HRESULT FolderWindow::ConfirmExternalArtifactTouch(const Pane pane,
                                                   const std::span<const std::filesystem::path> providerPaths,
                                                   FileOperationArtifacts::TouchGuardReceipt* const receiptOut) noexcept
{
    if (providerPaths.empty())
    {
        return E_INVALIDARG;
    }
    EnsureFileOperations();
    if (! _fileOperations)
    {
        return E_UNEXPECTED;
    }
    PaneState& state = pane == Pane::Left ? _leftPane : _rightPane;
    if (! state.fileSystem || state.pluginId.empty())
    {
        return E_UNEXPECTED;
    }
    return ConfirmExternalArtifactTouchForProvider(state.fileSystem.get(), state.pluginId, state.instanceContext, providerPaths, receiptOut, pane);
}

HRESULT FolderWindow::ConfirmExternalArtifactTouchForProvider(IFileSystem* fileSystem,
                                                              const std::wstring_view pluginId,
                                                              const std::wstring_view instanceContext,
                                                              const std::span<const std::filesystem::path> providerPaths,
                                                              FileOperationArtifacts::TouchGuardReceipt* const receiptOut,
                                                              const std::optional<Pane> anchorPane) noexcept
{
    if (! _fileOperations || ! fileSystem || pluginId.empty() || providerPaths.empty())
    {
        return E_INVALIDARG;
    }
    const FileOperationPromptDispatchScope promptDispatch(*this);
    return _fileOperations->ConfirmExternalArtifactTouch(fileSystem, pluginId, instanceContext, providerPaths, receiptOut, anchorPane);
}

void FolderWindow::EnsureFileOperations()
{
    if (_fileOperations)
    {
        return;
    }

    auto state = std::make_unique<FileOperationState>(*this);
    _fileOperations.reset(state.release());
}

uint64_t FolderWindow::CreateOrUpdateInformationalTask(const InformationalTaskUpdate& update) noexcept
{
    EnsureFileOperations();
    if (! _fileOperations)
    {
        return 0;
    }

    return _fileOperations->CreateOrUpdateInformationalTask(update);
}

void FolderWindow::DismissInformationalTask(uint64_t taskId) noexcept
{
    if (taskId == 0 || ! _fileOperations)
    {
        return;
    }

    _fileOperations->DismissInformationalTask(taskId);
}

FileOperations::OperationOptions FolderWindow::FileOperationState::CaptureOperationOptions(FileSystemOperation operation,
                                                                                           const std::wstring& sourcePluginId,
                                                                                           bool waitForOthers,
                                                                                           uint64_t initialSpeedLimitBytesPerSecond) const noexcept
{
    FileOperations::OperationOptions options{};
    if (_owner._settings)
    {
        if (operation == FILESYSTEM_COPY)
        {
            // Preserve/Skip is a Copy option. A Move relocates every link object as stored.
            const auto policy  = FolderWindowFileOperationsStateInternal::GetCopyReparsePointPolicyFromSettings(*_owner._settings, sourcePluginId);
            options.linkPolicy = policy == FolderWindowFileOperationsStateInternal::ReparsePointPolicy::Preserve ? FileOperations::LinkPolicy::Preserve
                                                                                                                 : FileOperations::LinkPolicy::Skip;
        }
        if (_owner._settings->fileOperations.has_value())
        {
            options.verifyAfterCopy = _owner._settings->fileOperations->verifyAfterCopy;
        }
    }
    options.executionMode                  = waitForOthers ? FileOperations::ExecutionMode::Queue : FileOperations::ExecutionMode::Parallel;
    const uint64_t effectiveBandwidthLimit = initialSpeedLimitBytesPerSecond == 0u
                                                 ? FolderWindowFileOperationsStateInternal::GetDefaultBandwidthLimitBytesPerSecondFromSettings(_owner._settings)
                                                 : initialSpeedLimitBytesPerSecond;
    if (effectiveBandwidthLimit != 0u)
    {
        options.bandwidthLimitBytesPerSecond = effectiveBandwidthLimit;
    }
    return options;
}

HRESULT FolderWindow::FileOperationState::AdmitOperation(FileSystemOperation operation,
                                                         FolderWindow::Pane sourcePane,
                                                         std::optional<FolderWindow::Pane> destinationPane,
                                                         const wil::com_ptr<IFileSystem>& fileSystem,
                                                         std::vector<std::filesystem::path> sourcePaths,
                                                         std::filesystem::path destinationFolder,
                                                         FileSystemFlags flags,
                                                         bool waitForOthers,
                                                         uint64_t initialSpeedLimitBytesPerSecond,
                                                         std::optional<ExecutionMode> executionMode,
                                                         bool requireConfirmation,
                                                         wil::com_ptr<IFileSystem> destinationFileSystem,
                                                         uint64_t* taskIdOut,
                                                         std::vector<FolderWindow::ResolvedFileOperationItem> resolvedItems,
                                                         std::wstring confirmationMessage,
                                                         std::wstring sourcePluginIdOverride,
                                                         std::wstring sourcePluginShortIdOverride,
                                                         std::optional<std::wstring> sourceInstanceIdOverride,
                                                         FileOperations::DeleteOrigin deleteOrigin,
                                                         std::optional<FileOperations::ConsentKind> capturedConsentKind,
                                                         std::optional<uint32_t> moveClipboardSequence,
                                                         std::function<HRESULT()> preWorkerReleaseBarrier,
                                                         std::function<HRESULT()> preConsumptionDecisionGate,
                                                         std::function<void(std::shared_ptr<const FileOperations::PreparationSnapshot>)> preparationObserver,
                                                         const FileOperations::ArchiveCleanupReceipt* archiveCleanup)
{
    const auto startedAt = std::chrono::steady_clock::now();
    if (taskIdOut)
    {
        *taskIdOut = 0u;
    }

    const auto reject = [&](HRESULT hr, FileOperations::PlanRejectionBucket bucket) noexcept -> HRESULT
    {
        Debug::Perf::Emit(L"fileops.plan.construct_us",
                          PlanRejectionBucketToString(bucket),
                          Debug::Perf::ElapsedUs(startedAt),
                          static_cast<uint64_t>(sourcePaths.size()),
                          0u,
                          hr);
        Debug::Perf::EmitValue(L"fileops.plan.rejection_bucket", static_cast<uint64_t>(bucket), hr);
        return hr;
    };

    if (! fileSystem)
    {
        return reject(E_POINTER, FileOperations::PlanRejectionBucket::MissingFileSystem);
    }
    if (sourcePaths.empty())
    {
        return reject(S_FALSE, FileOperations::PlanRejectionBucket::EmptySelection);
    }
    if (operation != FILESYSTEM_COPY && operation != FILESYSTEM_MOVE && operation != FILESYSTEM_DELETE)
    {
        return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::UnsupportedOperation);
    }
    if (capturedConsentKind.has_value() &&
        (operation != FILESYSTEM_DELETE || capturedConsentKind.value() != FileOperations::ConsentKind::ArchiveDeleteAfter ||
         (deleteOrigin != FileOperations::DeleteOrigin::PackCleanup && deleteOrigin != FileOperations::DeleteOrigin::UnpackCleanup)))
    {
        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MissingDestructiveConsent);
    }
    const FolderWindow::PaneState& sourceState = sourcePane == FolderWindow::Pane::Left ? _owner._leftPane : _owner._rightPane;
    const bool sourceUsesPaneFileSystem        = fileSystem.get() == sourceState.fileSystem.get();
    std::wstring sourcePluginId                = std::move(sourcePluginIdOverride);
    std::wstring sourcePluginShortId           = std::move(sourcePluginShortIdOverride);
    if (sourcePluginId.empty())
    {
        if (sourceUsesPaneFileSystem)
        {
            sourcePluginId      = sourceState.pluginId;
            sourcePluginShortId = sourceState.pluginShortId;
        }
        else if (! TryGetFileSystemPluginIdentity(fileSystem.get(), sourcePluginId, sourcePluginShortId))
        {
            return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MalformedEndpoint);
        }
    }
    else if (sourcePluginShortId.empty() && sourceUsesPaneFileSystem)
    {
        sourcePluginShortId = sourceState.pluginShortId;
    }
    const std::wstring sourceInstanceContext =
        sourceInstanceIdOverride.has_value() ? sourceInstanceIdOverride.value() : (sourceUsesPaneFileSystem ? sourceState.instanceContext : std::wstring{});
    if (sourcePluginId.empty())
    {
        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MalformedEndpoint);
    }

    const auto options = CaptureOperationOptions(operation, sourcePluginId, waitForOthers, initialSpeedLimitBytesPerSecond);

    if (moveClipboardSequence.has_value())
    {
        if (operation != FILESYSTEM_MOVE || moveClipboardSequence.value() == 0u || ! preWorkerReleaseBarrier)
        {
            return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::InvalidClipboardSequence);
        }
    }
    else if (preWorkerReleaseBarrier)
    {
        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::InvalidClipboardSequence);
    }

    std::wstring destinationPluginId        = sourcePluginId;
    std::wstring destinationPluginShortId   = sourcePluginShortId;
    std::wstring destinationInstanceContext = sourceInstanceContext;
    if (operation == FILESYSTEM_COPY || operation == FILESYSTEM_MOVE)
    {
        const wil::com_ptr<IFileSystem>& effectiveDestinationFileSystem = destinationFileSystem ? destinationFileSystem : fileSystem;
        const FolderWindow::PaneState* destinationState                 = nullptr;
        if (destinationPane.has_value())
        {
            destinationState = destinationPane.value() == FolderWindow::Pane::Left ? &_owner._leftPane : &_owner._rightPane;
            if (effectiveDestinationFileSystem.get() == destinationState->fileSystem.get())
            {
                destinationPluginId        = destinationState->pluginId;
                destinationPluginShortId   = destinationState->pluginShortId;
                destinationInstanceContext = destinationState->instanceContext;
            }
        }
        const bool destinationUsesPaneFileSystem = destinationState != nullptr && effectiveDestinationFileSystem.get() == destinationState->fileSystem.get();
        if (destinationFileSystem && ! destinationUsesPaneFileSystem)
        {
            if (! TryGetFileSystemPluginIdentity(effectiveDestinationFileSystem.get(), destinationPluginId, destinationPluginShortId))
            {
                return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MalformedEndpoint);
            }
            destinationInstanceContext.clear();
        }
        if (destinationPluginId.empty())
        {
            return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MalformedEndpoint);
        }
    }

    OperationConstruction construction{};
    construction.operation                  = operation;
    construction.sourcePane                 = sourcePane;
    construction.destinationPane            = destinationPane;
    construction.fileSystem                 = fileSystem;
    construction.destinationFileSystem      = std::move(destinationFileSystem);
    construction.sourcePaths                = std::move(sourcePaths);
    construction.destinationFolder          = std::move(destinationFolder);
    construction.flags                      = flags;
    construction.options                    = options;
    construction.executionMode              = executionMode;
    construction.resolvedItems              = std::move(resolvedItems);
    construction.sourcePluginId             = std::move(sourcePluginId);
    construction.sourcePluginShortId        = std::move(sourcePluginShortId);
    construction.sourceInstanceContext      = sourceInstanceContext;
    construction.destinationPluginId        = std::move(destinationPluginId);
    construction.destinationPluginShortId   = std::move(destinationPluginShortId);
    construction.destinationInstanceContext = std::move(destinationInstanceContext);
    construction.deleteOrigin               = deleteOrigin;
    construction.capturedConsentKind        = capturedConsentKind;
    construction.moveClipboardSequence      = moveClipboardSequence;
    construction.archiveCleanup             = archiveCleanup;
    OperationAdmission admission{};
    const HRESULT constructionHr = BuildOperationAdmission(std::move(construction), admission, startedAt);
    if (constructionHr != S_OK)
    {
        return constructionHr;
    }
    admission.requireConfirmation        = requireConfirmation;
    admission.confirmationMessage        = std::move(confirmationMessage);
    admission.preWorkerReleaseBarrier    = std::move(preWorkerReleaseBarrier);
    admission.preConsumptionDecisionGate = std::move(preConsumptionDecisionGate);
    admission.preparationObserver        = std::move(preparationObserver);

    uint64_t sourceCount  = 0u;
    uint64_t payloadBytes = 0u;
    for (const FileOperations::FileOperationPlan& plan : admission.plans)
    {
        sourceCount += PlanSourceCount(plan);
        payloadBytes += PlanPayloadBytes(plan);
    }
    const auto admissionStartedAt = std::chrono::steady_clock::now();
    const HRESULT admissionHr     = StartOperation(std::move(admission), taskIdOut);
    Debug::Perf::Emit(L"fileops.plan.admit_us",
                      admissionHr == S_OK ? L"accepted" : L"not-published",
                      Debug::Perf::ElapsedUs(admissionStartedAt),
                      sourceCount,
                      payloadBytes,
                      admissionHr);
    return admissionHr;
}

HRESULT FolderWindow::FileOperationState::BuildOperationAdmission(OperationConstruction construction,
                                                                  OperationAdmission& admissionOut,
                                                                  std::chrono::steady_clock::time_point startedAt,
                                                                  std::stop_token stop)
{
    const FileSystemOperation operation                                  = construction.operation;
    const FolderWindow::Pane sourcePane                                  = construction.sourcePane;
    const std::optional<FolderWindow::Pane> destinationPane              = construction.destinationPane;
    const wil::com_ptr<IFileSystem>& fileSystem                          = construction.fileSystem;
    wil::com_ptr_nothrow<IFileSystem> destinationFileSystem              = std::move(construction.destinationFileSystem);
    std::vector<std::filesystem::path> sourcePaths                       = std::move(construction.sourcePaths);
    const std::filesystem::path& destinationFolder                       = construction.destinationFolder;
    const FileSystemFlags flags                                          = construction.flags;
    const FileOperations::OperationOptions& options                      = construction.options;
    std::vector<FolderWindow::ResolvedFileOperationItem> resolvedItems   = std::move(construction.resolvedItems);
    const std::wstring& sourcePluginId                                   = construction.sourcePluginId;
    const std::wstring& sourcePluginShortId                              = construction.sourcePluginShortId;
    const std::wstring& sourceInstanceContext                            = construction.sourceInstanceContext;
    const std::wstring sourceInstanceId                                  = CanonicalInstanceId(sourceInstanceContext);
    const FileOperations::DeleteOrigin deleteOrigin                      = construction.deleteOrigin;
    const std::optional<FileOperations::ConsentKind> capturedConsentKind = construction.capturedConsentKind;
    const std::optional<uint32_t> moveClipboardSequence                  = construction.moveClipboardSequence;
    const FileOperations::ArchiveCleanupReceipt* archiveCleanup          = construction.archiveCleanup;

    const auto reject = [&](HRESULT hr, FileOperations::PlanRejectionBucket bucket) noexcept -> HRESULT
    {
        Debug::Perf::Emit(L"fileops.plan.construct_us",
                          PlanRejectionBucketToString(bucket),
                          Debug::Perf::ElapsedUs(startedAt),
                          static_cast<uint64_t>(sourcePaths.size()),
                          0u,
                          hr);
        Debug::Perf::EmitValue(L"fileops.plan.rejection_bucket", static_cast<uint64_t>(bucket), hr);
        return hr;
    };

    if (! fileSystem)
    {
        return reject(E_POINTER, FileOperations::PlanRejectionBucket::MissingFileSystem);
    }
    if (sourcePaths.empty())
    {
        return reject(S_FALSE, FileOperations::PlanRejectionBucket::EmptySelection);
    }
    if (operation != FILESYSTEM_COPY && operation != FILESYSTEM_MOVE && operation != FILESYSTEM_DELETE)
    {
        return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::UnsupportedOperation);
    }
    if (capturedConsentKind.has_value() &&
        (operation != FILESYSTEM_DELETE || capturedConsentKind.value() != FileOperations::ConsentKind::ArchiveDeleteAfter ||
         (deleteOrigin != FileOperations::DeleteOrigin::PackCleanup && deleteOrigin != FileOperations::DeleteOrigin::UnpackCleanup)))
    {
        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MissingDestructiveConsent);
    }
    if (sourcePluginId.empty() || (moveClipboardSequence.has_value() && (operation != FILESYSTEM_MOVE || moveClipboardSequence.value() == 0u)))
    {
        return reject(E_INVALIDARG,
                      moveClipboardSequence.has_value() ? FileOperations::PlanRejectionBucket::InvalidClipboardSequence
                                                        : FileOperations::PlanRejectionBucket::MalformedEndpoint);
    }

    if (FileOperations::IsArchiveCleanup(deleteOrigin))
    {
        if (! archiveCleanup)
            return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::MissingDestructiveConsent);

        if (operation != FILESYSTEM_DELETE || capturedConsentKind != FileOperations::ConsentKind::ArchiveDeleteAfter ||
            (flags & (FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_USE_RECYCLE_BIN)) != 0 || archiveCleanup->fileSystem.get() != fileSystem.get() ||
            archiveCleanup->pluginId != sourcePluginId || archiveCleanup->instanceContext != sourceInstanceContext ||
            archiveCleanup->sources.size() != sourcePaths.size() ||
            (deleteOrigin == FileOperations::DeleteOrigin::PackCleanup && (! archiveCleanup->publishedArchive || ! *archiveCleanup->publishedArchive)) ||
            (deleteOrigin == FileOperations::DeleteOrigin::UnpackCleanup && (! archiveCleanup->unpackOutputs || archiveCleanup->unpackOutputs->empty())))
        {
            return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MissingDestructiveConsent);
        }
    }
    else if (archiveCleanup)
    {
        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MissingDestructiveConsent);
    }

    struct SourcePartition final
    {
        FileOperations::QualifiedEndpoint endpoint;
        std::vector<size_t> originalIndices;
        std::vector<FileSystemCapabilitiesV2> capabilities;
        FileOperations::DeleteMode deleteMode = FileOperations::DeleteMode::Recycle;
    };
    std::vector<SourcePartition> sourcePartitions;
    sourcePartitions.reserve(sourcePaths.size());
    for (size_t index = 0; index < sourcePaths.size(); ++index)
    {
        if (stop.stop_requested())
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        const std::optional<FileSystemCapabilitiesV2> capabilities =
            TryGetCapabilities(fileSystem.get(), sourcePaths[index].native(), operation, sourcePluginId);
        if (! capabilities.has_value())
        {
            return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::MalformedEndpoint);
        }
        if (! capabilities->pathIdentity.has_value() || ! HasStablePathIdentity(capabilities.value()) || ! HasContainedCancellationRoute(capabilities.value()))
        {
            return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::MalformedEndpoint);
        }

        const auto deleteMode = operation == FILESYSTEM_DELETE ? ResolveDeleteMode(capabilities.value(), flags) : FileOperations::DeleteMode::Recycle;
        const auto matching   = std::ranges::find_if(sourcePartitions,
                                                     [&](const SourcePartition& partition) noexcept
        {
            return partition.endpoint.profileId == capabilities->pathProfileId && partition.endpoint.rootId == capabilities->rootId &&
                   partition.deleteMode == deleteMode;
        });
        if (matching != sourcePartitions.end())
        {
            if (! matching->endpoint.pathIdentity.has_value() ||
                ! SamePathIdentityContract(matching->endpoint.pathIdentity.value(), capabilities->pathIdentity.value()))
            {
                return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::MalformedEndpoint);
            }
            matching->originalIndices.push_back(index);
            matching->capabilities.push_back(capabilities.value());
            continue;
        }

        SourcePartition partition{};
        partition.deleteMode = deleteMode;
        partition.endpoint   = FileOperations::QualifiedEndpoint{
            .pluginId                            = sourcePluginId,
            .instanceId                          = sourceInstanceId,
            .profileId                           = capabilities->pathProfileId,
            .rootId                              = capabilities->rootId,
            .pathIdentity                        = capabilities->pathIdentity,
            .verificationHostReadback            = capabilities->verificationHostReadback,
            .verificationProviderBlake3Proof     = capabilities->verificationProviderBlake3Proof,
            .verificationWriterDigestProof       = capabilities->verificationWriterDigestProof,
            .verificationCapabilityCheckDeferred = capabilities->verificationCapabilityCheckDeferred,
            .cancellationAbort                   = capabilities->cancellationAbort,
            .cancellationDeadline                = capabilities->cancellationDeadline,
            .cancellationRouteClass              = capabilities->cancellationRouteClass,
            .providerWatchdogTimeoutMs           = capabilities->providerWatchdogTimeoutMs,
        };
        partition.originalIndices.push_back(index);
        partition.capabilities.push_back(capabilities.value());
        sourcePartitions.emplace_back(std::move(partition));
    }

    if (! resolvedItems.empty() && resolvedItems.size() != sourcePaths.size())
    {
        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::InvalidExplicitMappings);
    }
    FileOperations::FileOperationPlanGroup plans;
    plans.reserve(sourcePaths.size());
    std::vector<std::filesystem::path> groupedSourcePaths;
    groupedSourcePaths.reserve(sourcePaths.size());
    std::vector<FolderWindow::ResolvedFileOperationItem> groupedResolvedItems;
    groupedResolvedItems.reserve(resolvedItems.size());
    std::wstring destinationPluginShortId   = std::move(construction.destinationPluginShortId);
    std::wstring destinationInstanceContext = std::move(construction.destinationInstanceContext);
    if (operation == FILESYSTEM_COPY || operation == FILESYSTEM_MOVE)
    {
        if (destinationFolder.empty())
        {
            return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MalformedDestination);
        }

        IFileSystem* const effectiveDestinationFileSystem = destinationFileSystem ? destinationFileSystem.get() : fileSystem.get();
        const std::wstring& destinationPluginId           = construction.destinationPluginId;
        std::wstring destinationInstanceId                = CanonicalInstanceId(destinationInstanceContext);
        if (destinationPluginId.empty())
        {
            return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MalformedEndpoint);
        }

        if (stop.stop_requested())
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        const std::optional<FileSystemCapabilitiesV2> destinationCapabilities =
            TryGetCapabilities(effectiveDestinationFileSystem, destinationFolder.native(), operation, destinationPluginId);
        if (! destinationCapabilities.has_value())
        {
            return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::MalformedEndpoint);
        }
        if (! destinationCapabilities->pathIdentity.has_value() || ! HasStablePathIdentity(destinationCapabilities.value()) ||
            ! HasContainedCancellationRoute(destinationCapabilities.value()))
        {
            return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::MalformedEndpoint);
        }

        const FileOperations::QualifiedEndpoint destinationEndpoint{
            .pluginId                            = destinationPluginId,
            .instanceId                          = std::move(destinationInstanceId),
            .profileId                           = destinationCapabilities->pathProfileId,
            .rootId                              = destinationCapabilities->rootId,
            .pathIdentity                        = destinationCapabilities->pathIdentity,
            .verificationHostReadback            = destinationCapabilities->verificationHostReadback,
            .verificationProviderBlake3Proof     = destinationCapabilities->verificationProviderBlake3Proof,
            .verificationWriterDigestProof       = destinationCapabilities->verificationWriterDigestProof,
            .verificationCapabilityCheckDeferred = destinationCapabilities->verificationCapabilityCheckDeferred,
            .cancellationAbort                   = destinationCapabilities->cancellationAbort,
            .cancellationDeadline                = destinationCapabilities->cancellationDeadline,
            .cancellationRouteClass              = destinationCapabilities->cancellationRouteClass,
            .providerWatchdogTimeoutMs           = destinationCapabilities->providerWatchdogTimeoutMs,
        };
        wil::com_ptr_nothrow<IFileSystemObjectBinding> sourceBinding;
        wil::com_ptr_nothrow<IFileSystemObjectBinding> destinationBinding;
        if (operation == FILESYSTEM_MOVE)
        {
            static_cast<void>(fileSystem->QueryInterface(__uuidof(IFileSystemObjectBinding), sourceBinding.put_void()));
            static_cast<void>(effectiveDestinationFileSystem->QueryInterface(__uuidof(IFileSystemObjectBinding), destinationBinding.put_void()));
        }

        for (const SourcePartition& partition : sourcePartitions)
        {
            const bool sameEndpoint = QualifiedEndpointsMatchImpl(partition.endpoint, destinationEndpoint);
            const bool providerNativeMoveAdvertised =
                operation == FILESYSTEM_MOVE && sameEndpoint && destinationCapabilities->moveOperation && destinationCapabilities->nativeMoveOperation &&
                std::ranges::all_of(partition.capabilities, [](const FileSystemCapabilitiesV2& sourceCapabilities) noexcept {
                return sourceCapabilities.moveOperation && sourceCapabilities.nativeMoveOperation;
            });
            const bool nativeMoveQualified = providerNativeMoveAdvertised;
            std::optional<FileSystemCapabilitiesV2> destinationCopyCapabilities;
            std::vector<FileSystemCapabilitiesV2> sourceCopyCapabilities;
            if (operation == FILESYSTEM_MOVE && ! nativeMoveQualified)
            {
                destinationCopyCapabilities =
                    TryGetCapabilities(effectiveDestinationFileSystem, destinationFolder.native(), FILESYSTEM_COPY, destinationPluginId);
                if (! destinationCopyCapabilities.has_value() || destinationCopyCapabilities->pathProfileId != destinationCapabilities->pathProfileId ||
                    destinationCopyCapabilities->rootId != destinationCapabilities->rootId || ! destinationCopyCapabilities->pathIdentity.has_value() ||
                    ! SamePathIdentityContract(destinationCopyCapabilities->pathIdentity.value(), destinationCapabilities->pathIdentity.value()))
                {
                    return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::MalformedEndpoint);
                }

                sourceCopyCapabilities.reserve(partition.capabilities.size());
                for (size_t capabilityIndex = 0u; capabilityIndex < partition.capabilities.size(); ++capabilityIndex)
                {
                    if (stop.stop_requested())
                        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
                    const size_t originalIndex = partition.originalIndices[capabilityIndex];
                    std::optional<FileSystemCapabilitiesV2> sourceCopy =
                        TryGetCapabilities(fileSystem.get(), sourcePaths[originalIndex].native(), FILESYSTEM_COPY, sourcePluginId);
                    if (! sourceCopy.has_value() || sourceCopy->pathProfileId != partition.capabilities[capabilityIndex].pathProfileId ||
                        sourceCopy->rootId != partition.capabilities[capabilityIndex].rootId || ! sourceCopy->pathIdentity.has_value() ||
                        ! SamePathIdentityContract(sourceCopy->pathIdentity.value(), partition.capabilities[capabilityIndex].pathIdentity.value()))
                    {
                        return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::MalformedEndpoint);
                    }
                    sourceCopyCapabilities.emplace_back(std::move(sourceCopy.value()));
                }
            }

            bool copyPairQualified = operation == FILESYSTEM_COPY;
            if (destinationCopyCapabilities.has_value() || operation == FILESYSTEM_COPY)
            {
                const FileSystemCapabilitiesV2& effectiveDestinationCapabilities =
                    operation == FILESYSTEM_MOVE ? destinationCopyCapabilities.value() : destinationCapabilities.value();
                copyPairQualified = true;
                for (size_t capabilityIndex = 0u; capabilityIndex < partition.capabilities.size(); ++capabilityIndex)
                {
                    if (stop.stop_requested())
                        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
                    const FileSystemCapabilitiesV2& sourceCapabilities =
                        operation == FILESYSTEM_MOVE ? sourceCopyCapabilities[capabilityIndex] : partition.capabilities[capabilityIndex];
                    const bool itemCopyQualified =
                        sameEndpoint ? CapabilitiesAllowSameFileSystemOperation(sourceCapabilities, FILESYSTEM_COPY) &&
                                           CapabilitiesAllowSameFileSystemOperation(effectiveDestinationCapabilities, FILESYSTEM_COPY)
                                     : CapabilityPairAllowsCrossFileSystemCopyMove(
                                           sourceCapabilities, sourcePluginId, effectiveDestinationCapabilities, destinationPluginId, FILESYSTEM_COPY);
                    if (! itemCopyQualified)
                    {
                        copyPairQualified = false;
                        break;
                    }
                }
            }

            FileOperations::OperationStrategy strategy = FileOperations::OperationStrategy::Copy;
            if (operation == FILESYSTEM_MOVE)
            {
                const bool movePairQualified =
                    sameEndpoint ? destinationCapabilities->moveOperation &&
                                       std::ranges::all_of(partition.capabilities,
                                                           [](const FileSystemCapabilitiesV2& capabilities) noexcept { return capabilities.moveOperation; })
                                 : std::ranges::all_of(partition.capabilities,
                                                       [&](const FileSystemCapabilitiesV2& capabilities) noexcept
                {
                    return ! stop.stop_requested() && CapabilityPairAllowsCrossFileSystemCopyMove(
                                                          capabilities, sourcePluginId, destinationCapabilities.value(), destinationPluginId, FILESYSTEM_MOVE);
                });
                if (stop.stop_requested())
                    return HRESULT_FROM_WIN32(ERROR_CANCELLED);
                const bool sourceBoundDelete =
                    ! sourceCopyCapabilities.empty() &&
                    std::ranges::all_of(partition.capabilities,
                                        [](const FileSystemCapabilitiesV2& capabilities) noexcept { return capabilities.boundDelete; }) &&
                    std::ranges::all_of(sourceCopyCapabilities, [](const FileSystemCapabilitiesV2& capabilities) noexcept { return capabilities.boundDelete; });
                const bool sourceConditionalDelete = ! sourceCopyCapabilities.empty() &&
                                                     std::ranges::all_of(partition.capabilities, [](const FileSystemCapabilitiesV2& capabilities) noexcept {
                    return capabilities.conditionalDelete;
                }) && std::ranges::all_of(sourceCopyCapabilities, [](const FileSystemCapabilitiesV2& capabilities) noexcept {
                    return capabilities.conditionalDelete;
                });
                const bool destinationExclusiveStage =
                    destinationCopyCapabilities.has_value() && destinationCapabilities->exclusiveStage && destinationCopyCapabilities->exclusiveStage;
                const bool destinationConditionalPublish =
                    destinationCopyCapabilities.has_value() && destinationCapabilities->conditionalPublish && destinationCopyCapabilities->conditionalPublish;
                const FileOperations::MoveStrategyQualificationFacts facts{
                    .nativeMoveQualified           = nativeMoveQualified,
                    .copyPairQualified             = copyPairQualified,
                    .movePairQualified             = movePairQualified,
                    .sourceBoundDelete             = sourceBoundDelete,
                    .sourceConditionalDelete       = sourceConditionalDelete,
                    .destinationExclusiveStage     = destinationExclusiveStage,
                    .destinationConditionalPublish = destinationConditionalPublish,
                    .sourceBindingAvailable        = static_cast<bool>(sourceBinding),
                    .destinationBindingAvailable   = static_cast<bool>(destinationBinding),
                    .destinationWriterDigestProof  = destinationCapabilities->verificationWriterDigestProof,
                };
                const std::optional<FileOperations::OperationStrategy> selected = FileOperations::SelectMoveStrategy(facts);
                if (! selected.has_value())
                {
                    return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::UnsupportedOperation);
                }
                strategy = selected.value();
            }
            else if (! copyPairQualified)
            {
                return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::UnsupportedOperation);
            }

            FileOperations::TransferPlan transfer{};
            transfer.intent              = operation == FILESYSTEM_MOVE ? FileOperations::TransferIntent::Move : FileOperations::TransferIntent::Copy;
            transfer.strategy            = strategy;
            transfer.sourceEndpoint      = partition.endpoint;
            transfer.destinationEndpoint = destinationEndpoint;
            transfer.destination.providerFolderPath = destinationFolder.native();
            transfer.options                        = options;
            transfer.selectedItems.reserve(partition.originalIndices.size());
            if (! resolvedItems.empty())
            {
                transfer.explicitMappings.reserve(partition.originalIndices.size());
            }
            for (size_t childIndex = 0; childIndex < partition.originalIndices.size(); ++childIndex)
            {
                if (stop.stop_requested())
                    return HRESULT_FROM_WIN32(ERROR_CANCELLED);
                const size_t originalIndex              = partition.originalIndices[childIndex];
                const std::filesystem::path& sourcePath = sourcePaths[originalIndex];
                transfer.selectedItems.emplace_back(FileOperations::QualifiedSourceItem{.providerPath = sourcePath.native()});
                groupedSourcePaths.push_back(sourcePath);
                std::wstring destinationLeaf;
                if (! resolvedItems.empty())
                {
                    if (resolvedItems[originalIndex].sourcePath != sourcePath || resolvedItems[originalIndex].destinationPath.empty())
                    {
                        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::InvalidExplicitMappings);
                    }
                    transfer.explicitMappings.emplace_back(FileOperations::TransferDestinationMapping{
                        .sourceIndex             = childIndex,
                        .destinationProviderPath = resolvedItems[originalIndex].destinationPath.native(),
                    });
                    groupedResolvedItems.push_back(resolvedItems[originalIndex]);
                    if (! TryGetFileSystemLeafName(
                            destinationEndpoint.pathIdentity.value(), resolvedItems[originalIndex].destinationPath.native(), destinationLeaf))
                    {
                        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::InvalidExplicitMappings);
                    }
                }
                else if (! TryGetFileSystemLeafName(partition.endpoint.pathIdentity.value(), sourcePath.native(), destinationLeaf))
                {
                    return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MalformedSource);
                }
                // R0-RC3 (9) / R1d-OR1: the destination provider's child-name contract admits every
                // leaf before any path is joined, but that is a provider call, so it runs in
                // Preparing on the task thread (`Task::PrepareTransferDestinationNames`) under the
                // cancel watch, not here on the UI thread. Admission only proves the leaf has a shape.
            }
            if (moveClipboardSequence.has_value())
            {
                transfer.moveClipboardSequence = FileOperations::ClipboardSequence{.windowsSequenceNumber = moveClipboardSequence.value()};
            }
            plans.emplace_back(std::move(transfer));
        }
    }
    else
    {
        for (const SourcePartition& partition : sourcePartitions)
        {
            if (std::ranges::any_of(partition.capabilities, [&](const FileSystemCapabilitiesV2& capabilities) noexcept {
                return ! CapabilitiesAllowSameFileSystemOperation(capabilities, operation, flags);
            }))
            {
                return reject(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED), FileOperations::PlanRejectionBucket::UnsupportedOperation);
            }

            FileOperations::DeletePlan deletion{};
            deletion.endpoint = partition.endpoint;
            deletion.mode     = partition.deleteMode;
            if (deletion.mode == FileOperations::DeleteMode::Permanent)
            {
                // C1: no provider call here. A provider without bound objects runs its
                // contract-tested native delete, which consumes the selected path and returns its
                // own receipt (R0f). Every other root is pinned by Preparing on the task thread, and
                // the confirmation follows on the card once it is.
                HRESULT bindingStatus = S_OK;
                switch (QueryObjectBindingSupport(fileSystem.get(), bindingStatus))
                {
                    case ObjectBindingSupport::Unsupported: deletion.nativeAuthority = true; break;
                    case ObjectBindingSupport::Failed:
                        return reject(FAILED(bindingStatus) ? bindingStatus : HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED),
                                      FileOperations::PlanRejectionBucket::MalformedSource);
                    case ObjectBindingSupport::Supported: break;
                }
            }
            deletion.selectedItems.reserve(partition.originalIndices.size());
            for (const size_t originalIndex : partition.originalIndices)
            {
                const std::filesystem::path& sourcePath = sourcePaths[originalIndex];
                if (archiveCleanup)
                {
                    const auto approved = archiveCleanup->sources.find(sourcePath.native());
                    if (approved == archiveCleanup->sources.end())
                        return reject(E_INVALIDARG, FileOperations::PlanRejectionBucket::MalformedSource);
                    deletion.selectedItems.emplace_back(FileOperations::QualifiedSourceItem{
                        .providerPath    = sourcePath.native(),
                        .ingressSnapshot = approved->second,
                    });
                }
                else
                {
                    deletion.selectedItems.emplace_back(FileOperations::QualifiedSourceItem{.providerPath = sourcePath.native()});
                }
                groupedSourcePaths.push_back(sourcePath);
            }
            deletion.origin    = deleteOrigin;
            deletion.recursive = (flags & FILESYSTEM_FLAG_RECURSIVE) != 0;
            deletion.options   = options;
            plans.emplace_back(std::move(deletion));
        }
    }

    sourcePaths = std::move(groupedSourcePaths);
    if (! resolvedItems.empty())
    {
        resolvedItems = std::move(groupedResolvedItems);
    }

    uint64_t sourceCount  = 0u;
    uint64_t payloadBytes = 0u;
    for (const FileOperations::FileOperationPlan& plan : plans)
    {
        FileOperations::PlanRejectionBucket rejectionBucket = FileOperations::PlanRejectionBucket::None;
        const HRESULT validationHr                          = ValidatePlanImpl(plan, &rejectionBucket, true);
        if (FAILED(validationHr))
        {
            return reject(validationHr, rejectionBucket);
        }
        sourceCount += PlanSourceCount(plan);
        payloadBytes += PlanPayloadBytes(plan);
    }

    const uint64_t constructionUs = Debug::Perf::ElapsedUs(startedAt);
    Debug::Perf::Emit(L"fileops.plan.construct_us",
                      plans.size() == 1u ? L"accepted-envelope" : L"accepted-mixed-root-group",
                      constructionUs,
                      sourceCount,
                      payloadBytes,
                      S_OK);
    Debug::Perf::EmitValue(L"fileops.plan.source_count", sourceCount);
    Debug::Perf::EmitValue(L"fileops.plan.payload_bytes", payloadBytes);

    const bool hasPermanentDelete = operation == FILESYSTEM_DELETE && std::ranges::any_of(sourcePartitions, [](const SourcePartition& partition) noexcept {
        return partition.deleteMode == FileOperations::DeleteMode::Permanent;
    });
    const bool hasRecycle         = operation == FILESYSTEM_DELETE && std::ranges::any_of(sourcePartitions, [](const SourcePartition& partition) noexcept {
        return partition.deleteMode == FileOperations::DeleteMode::Recycle;
    });
    const auto admittedFlags      = hasPermanentDelete && ! hasRecycle ? static_cast<FileSystemFlags>(flags & ~FILESYSTEM_FLAG_USE_RECYCLE_BIN) : flags;

    ExecutionMode executionMode = ExecutionMode::PerItem;
    if (! hasPermanentDelete && construction.executionMode.has_value())
    {
        executionMode = construction.executionMode.value();
    }
    else if (hasRecycle && ! hasPermanentDelete &&
             std::ranges::all_of(plans,
                                 [](const FileOperations::FileOperationPlan& plan) noexcept
    {
        const auto* deletion = std::get_if<FileOperations::DeletePlan>(&plan);
        return deletion != nullptr && deletion->mode == FileOperations::DeleteMode::Recycle && FileOperations::IsLocalFileSystemEndpoint(deletion->endpoint);
    }))
    {
        // The Local provider batches same-parent items in one Shell operation. The route
        // depends on the admitted plans, so every ordinary Recycle ingress can use it.
        executionMode = ExecutionMode::BulkItems;
    }

    OperationAdmission admission{};
    admission.plans                      = std::move(plans);
    admission.sourcePane                 = sourcePane;
    admission.destinationPane            = destinationPane;
    admission.fileSystem                 = fileSystem;
    admission.destinationFileSystem      = std::move(destinationFileSystem);
    admission.flags                      = admittedFlags;
    admission.executionMode              = executionMode;
    admission.resolvedItems              = std::move(resolvedItems);
    admission.sourcePluginShortId        = sourcePluginShortId;
    admission.sourceInstanceContext      = sourceInstanceContext;
    admission.destinationPluginShortId   = std::move(destinationPluginShortId);
    admission.destinationInstanceContext = std::move(destinationInstanceContext);
    admission.capturedConsentKind        = capturedConsentKind;
    if (archiveCleanup)
    {
        admission.capturedArchiveArtifactTouch = archiveCleanup->artifactTouch;
        admission.archiveOutputLease           = archiveCleanup->publishedArchive;
        admission.archiveUnpackOutputLease     = archiveCleanup->unpackOutputs;
    }

    admissionOut = std::move(admission);
    return S_OK;
}

HRESULT FolderWindow::FileOperationState::Task::PreparePaneTransferAdmission() noexcept
{
    const auto selected = LoadSelectedAdmission();
    if (! selected || ! selected->destination || selected->plans || ! _paneTransferOptions || ! _fileSystem)
        return E_UNEXPECTED;
    const auto& destination = *selected->destination;
    OperationConstruction construction{};
    construction.operation                  = _operation;
    construction.sourcePane                 = _sourcePane;
    construction.destinationPane            = destination.pane;
    construction.fileSystem                 = _fileSystem;
    construction.sourcePaths                = _sourcePaths;
    construction.destinationFolder          = destination.folder;
    construction.flags                      = _flags;
    construction.options                    = *_paneTransferOptions;
    construction.executionMode              = _executionMode;
    construction.sourcePluginId             = _sourcePluginId;
    construction.sourcePluginShortId        = _sourcePluginShortId;
    construction.sourceInstanceContext      = _sourceInstanceContext;
    construction.destinationPluginId        = destination.pluginId;
    construction.destinationPluginShortId   = destination.pluginShortId;
    construction.destinationInstanceContext = destination.instanceContext;

    OperationAdmission admission{};
    const HRESULT buildHr = BuildOperationAdmission(std::move(construction), admission, std::chrono::steady_clock::now(), _stopToken);
    if (CancelRequestedDurable())
        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
    if (buildHr != S_OK)
        return FAILED(buildHr) ? buildHr : E_UNEXPECTED;

    const auto admissionStartedAt = std::chrono::steady_clock::now();
    uint64_t payloadBytes         = 0u;
    for (const auto& plan : admission.plans)
        payloadBytes += PlanPayloadBytes(plan);
    const auto finish = [&](HRESULT hr) noexcept
    {
        Debug::Perf::Emit(L"fileops.plan.admit_us",
                          hr == S_OK ? L"accepted" : L"not-published",
                          Debug::Perf::ElapsedUs(admissionStartedAt),
                          static_cast<uint64_t>(_sourcePaths.size()),
                          payloadBytes,
                          hr);
        return hr;
    };

    // The card and per-item receipts already describe this exact selection. A changed
    // route must never regroup it or silently downgrade a requested Move to a Copy.
    auto* transfer = admission.plans.size() == 1u ? std::get_if<FileOperations::TransferPlan>(&admission.plans.front()) : nullptr;
    if (! transfer || transfer->sourceEndpoint.pluginId != _sourcePluginId || transfer->destinationEndpoint.pluginId != destination.pluginId ||
        transfer->sourceEndpoint.profileId != L"local-win32" || transfer->destinationEndpoint.profileId != L"local-win32" ||
        transfer->strategy == FileOperations::OperationStrategy::CopyOnly || ! transfer->explicitMappings.empty() ||
        transfer->moveClipboardSequence.has_value() || transfer->destination.providerFolderPath != destination.folder.native() ||
        ! std::ranges::equal(
            transfer->selectedItems, _sourcePaths, [](const auto& item, const auto& path) noexcept { return item.providerPath == path.native(); }))
        return finish(HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));

    const auto verification = PlannedVerificationAvailability(admission.plans);
    if (verification == HOST_FILE_OPERATION_VERIFICATION_UNSUPPORTED || verification == HOST_FILE_OPERATION_VERIFICATION_NOT_APPLICABLE)
        transfer->options.verifyAfterCopy = false;

    std::optional<FileOperationArtifacts::TouchGuardReceipt> touch;
    const HRESULT touchHr = PrepareArtifactTouchGuard(admission.plans, _fileSystem.get(), destination.fileSystem.get(), touch);
    if (touchHr != S_OK || CancelRequestedDurable())
        return finish(FAILED(touchHr) ? touchHr : HRESULT_FROM_WIN32(ERROR_CANCELLED));
    StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(std::move(admission.plans)),
               touch ? std::make_shared<const FileOperationArtifacts::TouchGuardReceipt>(std::move(*touch)) : nullptr);
    return finish(S_OK);
}

HRESULT FolderWindow::FileOperationState::AdmitInlineRename(FolderWindow::Pane sourcePane,
                                                            const wil::com_ptr<IFileSystem>& fileSystem,
                                                            std::filesystem::path sourcePath,
                                                            std::wstring finalLeafName,
                                                            uint64_t* taskIdOut,
                                                            std::filesystem::path* providerParentPathOut)
{
#ifdef ENABLE_TESTS
    FolderWindowFileOperationsStateInternal::g_fileOpsInlineRenameAdmissionThreadId.store(GetCurrentThreadId(), std::memory_order_release);
#endif
    if (taskIdOut)
    {
        *taskIdOut = 0u;
    }
    if (providerParentPathOut)
    {
        providerParentPathOut->clear();
    }
    if (! fileSystem)
    {
        return E_POINTER;
    }
    if (sourcePath.empty() || finalLeafName.empty())
    {
        return E_INVALIDARG;
    }

    const FolderWindow::PaneState& sourceState = sourcePane == FolderWindow::Pane::Left ? _owner._leftPane : _owner._rightPane;
    if (sourceState.fileSystem.get() != fileSystem.get() || sourceState.pluginId.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const std::optional<FileSystemCapabilitiesV2> capabilities =
        TryGetCapabilities(fileSystem.get(), sourcePath.native(), FILESYSTEM_RENAME, sourceState.pluginId);
    if (! capabilities.has_value() || ! capabilities->renameOperation || ! HasStablePathIdentity(capabilities.value()) ||
        ! HasContainedCancellationRoute(capabilities.value()))
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    std::wstring providerParentPath;
    if (! TryGetFileSystemParentPath(capabilities->pathIdentity.value(), sourcePath.native(), providerParentPath))
    {
        return E_INVALIDARG;
    }
    // C1 (b0): the destination provider's child-name contract is a provider call, so it runs in
    // Preparing on the task thread (`Task::PrepareTransferDestinationNames`), which fills the
    // join and collision key below or fails the task on its card with the provider's reason.
    // Admission only proves the leaf is not empty and the source has a parent.

    FileOperations::RenamePlan rename{};
    rename.origin   = FileOperations::RenameOrigin::InlineRename;
    rename.endpoint = FileOperations::QualifiedEndpoint{
        .pluginId                            = sourceState.pluginId,
        .instanceId                          = CanonicalInstanceId(sourceState.instanceContext),
        .profileId                           = capabilities->pathProfileId,
        .rootId                              = capabilities->rootId,
        .pathIdentity                        = capabilities->pathIdentity,
        .verificationHostReadback            = capabilities->verificationHostReadback,
        .verificationProviderBlake3Proof     = capabilities->verificationProviderBlake3Proof,
        .verificationWriterDigestProof       = capabilities->verificationWriterDigestProof,
        .verificationCapabilityCheckDeferred = capabilities->verificationCapabilityCheckDeferred,
        .cancellationAbort                   = capabilities->cancellationAbort,
        .cancellationDeadline                = capabilities->cancellationDeadline,
        .cancellationRouteClass              = capabilities->cancellationRouteClass,
        .providerWatchdogTimeoutMs           = capabilities->providerWatchdogTimeoutMs,
    };
    rename.finalMappings.emplace_back(FileOperations::RenameStep{
        .source        = FileOperations::QualifiedSourceItem{.providerPath = sourcePath.native()},
        .finalLeafName = std::move(finalLeafName),
    });
    // Inline F2 is the explicit global-Queue exception. Overlapping mutation roots remain gated
    // by EnterOperation's identity-aware interlock.
    rename.options.executionMode = FileOperations::ExecutionMode::Parallel;

    FileOperations::PlanRejectionBucket rejection = FileOperations::PlanRejectionBucket::None;
    const HRESULT validationHr                    = FileOperations::ValidatePlan(rename, &rejection);
    if (FAILED(validationHr))
    {
        Debug::Perf::EmitValue(L"fileops.plan.rejection_bucket", static_cast<uint64_t>(rejection), validationHr);
        return validationHr;
    }

    OperationAdmission admission{};
    admission.plans.emplace_back(std::move(rename));
    admission.sourcePane            = sourcePane;
    admission.fileSystem            = fileSystem;
    admission.executionMode         = ExecutionMode::PerItem;
    admission.sourcePluginShortId   = sourceState.pluginShortId;
    admission.sourceInstanceContext = sourceState.instanceContext;
    const HRESULT startHr           = StartOperation(std::move(admission), taskIdOut);
    if (SUCCEEDED(startHr) && providerParentPathOut)
    {
        *providerParentPathOut = std::filesystem::path(std::move(providerParentPath));
    }
    return startHr;
}

HRESULT FolderWindow::FileOperationState::Task::PrepareBatchRenameAdmission() noexcept
{
    if (! _pendingBatchRenameAdmission.has_value())
    {
        return S_OK;
    }

    BatchRenameAdmissionInput input = std::move(_pendingBatchRenameAdmission.value());
    _pendingBatchRenameAdmission.reset();
    const auto workerStartedAt              = std::chrono::steady_clock::now();
    const uint64_t rowCount                 = static_cast<uint64_t>(input.operations.size());
    uint64_t capabilityCallCount            = 0u;
    uint64_t bindCallCount                  = 0u;
    uint64_t providerNameQueryCount         = 0u;
    uint64_t providerNameArenaFallbackCount = 0u;
    uint64_t cycleCount                     = 0u;
    HRESULT result                          = E_UNEXPECTED;
    std::wstring_view detail                = L"not-published";
    const auto emitAdmission                = wil::scope_exit([&]() noexcept
    {
        const uint64_t wallUs       = Debug::Perf::ElapsedUs(input.startedAt);
        const uint64_t workerWallUs = Debug::Perf::ElapsedUs(workerStartedAt);
        Debug::Perf::Emit(L"batchrename.admit.us", detail, wallUs, rowCount, cycleCount, result);
        Debug::Perf::Emit(L"batchrename.admission.wall_us", detail, wallUs, rowCount, 0u, result);
        Debug::Perf::Emit(L"batchrename.admission.worker_wall_us", detail, workerWallUs, rowCount, 0u, result);
        Debug::Perf::EmitValue(L"batchrename.admission.ui_capture_us", input.uiCaptureUs, result);
        Debug::Perf::EmitValue(L"batchrename.admission.capability_calls", capabilityCallCount, result);
        Debug::Perf::EmitValue(L"batchrename.admission.bind_calls", bindCallCount, result);
        Debug::Perf::EmitValue(L"batchrename.admission.provider_name_queries", providerNameQueryCount, result);
        Debug::Perf::EmitValue(L"batchrename.admission.provider_name_arena_fallbacks", providerNameArenaFallbackCount, result);
        Debug::Perf::EmitValue(L"batchrename.admission.retained_bindings", 0u, result);
        if (input.origin == FileOperations::RenameOrigin::ChangeCase)
        {
            Debug::Perf::Emit(L"changecase.admission.wall_us", detail, wallUs, rowCount, cycleCount, result);
            Debug::Perf::Emit(L"changecase.admission.worker_wall_us", detail, workerWallUs, rowCount, 0u, result);
            Debug::Perf::EmitValue(L"changecase.admission.ui_capture_us", input.uiCaptureUs, result);
            Debug::Perf::EmitValue(L"changecase.admission.capability_calls", capabilityCallCount, result);
            Debug::Perf::EmitValue(L"changecase.admission.bind_calls", bindCallCount, result);
            Debug::Perf::EmitValue(L"changecase.admission.provider_name_queries", providerNameQueryCount, result);
            Debug::Perf::EmitValue(L"changecase.admission.retained_bindings", 0u, result);
        }
        if (FolderWindowFileOperationsStateInternal::IsCancellationStatus(result))
        {
            const ULONGLONG cancelRequestedTick = _cancelRequestedTick.load(std::memory_order_acquire);
            const ULONGLONG nowTick             = GetTickCount64();
            const uint64_t cancelLatencyUs = cancelRequestedTick != 0u && nowTick >= cancelRequestedTick ? (nowTick - cancelRequestedTick) * 1'000u : wallUs;
            Debug::Perf::EmitValue(L"batchrename.admission.cancel_latency_us", cancelLatencyUs, result);
            if (input.origin == FileOperations::RenameOrigin::ChangeCase)
            {
                Debug::Perf::EmitValue(L"changecase.admission.cancel_latency_us", cancelLatencyUs, result);
            }
        }
    });

    if (! _fileSystem)
    {
        result = E_POINTER;
        return result;
    }
    if (input.operations.empty() || _sourcePluginId.empty())
    {
        result = E_INVALIDARG;
        return result;
    }
    if (_cancelled.load(std::memory_order_acquire) || _stopToken.stop_requested())
    {
        result = HRESULT_FROM_WIN32(ERROR_CANCELLED);
        return result;
    }

    FileOperations::RenamePlan rename{};
    rename.origin                = input.origin;
    rename.options.executionMode = input.executionMode;
    rename.finalMappings.reserve(input.operations.size());

    constexpr FileSystemBindFlags ingressBindFlags =
        static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA | FILESYSTEM_BIND_RENAME);
    wil::com_ptr_nothrow<IFileSystemRouteCapabilities> route;
    const HRESULT routeHr = _fileSystem->QueryInterface(__uuidof(IFileSystemRouteCapabilities), route.put_void());
    if (FAILED(routeHr) || ! route)
    {
        result = FAILED(routeHr) ? routeHr : HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        return result;
    }
    const auto probedRename = _fileSystem.try_query<IFileSystemScheduledProbedRename>();
    rename.scheduledProbed  = probedRename && ! _fileSystem.try_query<IFileSystemObjectBinding>();
    if (rename.scheduledProbed)
    {
        if (! _fileSystem.try_query<IFileSystemIO>())
        {
            result = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            return result;
        }
        _scheduledProbedRenameSources.reserve(input.operations.size());
    }

    std::optional<FileSystemCapabilitiesV2> firstCapabilities;
    for (BatchRenameExecutionOp& operation : input.operations)
    {
        if (_cancelled.load(std::memory_order_acquire) || _stopToken.stop_requested())
        {
            result = HRESULT_FROM_WIN32(ERROR_CANCELLED);
            return result;
        }
        if (operation.originalSource.empty() || operation.finalLeaf.empty() || operation.providerFinalPath.empty() || operation.providerParentKey.empty() ||
            operation.providerSourceCollisionKey.empty() || operation.providerFinalCollisionKey.empty())
        {
            result = E_INVALIDARG;
            return result;
        }
        operation.depth = PathDepthKey(operation.originalSource);

        ++capabilityCallCount;
        std::optional<FileSystemCapabilitiesV2> capabilities =
            TryGetCapabilities(_fileSystem.get(), operation.originalSource.native(), FILESYSTEM_RENAME, _sourcePluginId);
        if (_cancelled.load(std::memory_order_acquire) || _stopToken.stop_requested())
        {
            result = HRESULT_FROM_WIN32(ERROR_CANCELLED);
            return result;
        }
        if (! capabilities.has_value() || ! capabilities->renameOperation || ! HasStablePathIdentity(capabilities.value()) ||
            ! HasContainedCancellationRoute(capabilities.value()))
        {
            result = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            return result;
        }
        if (! firstCapabilities.has_value())
        {
            firstCapabilities = capabilities;
        }
        else if (capabilities->pathProfileId != firstCapabilities->pathProfileId || capabilities->rootId != firstCapabilities->rootId ||
                 ! SamePathIdentityContract(capabilities->pathIdentity.value(), firstCapabilities->pathIdentity.value()))
        {
            // One RenamePlan owns one executable identity domain. A mixed-root request must be
            // split by its caller before the single admission barrier.
            result = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            return result;
        }

        std::wstring parentPath;
        if (! TryGetFileSystemParentPath(capabilities->pathIdentity.value(), operation.originalSource.native(), parentPath))
        {
            result = E_INVALIDARG;
            return result;
        }
        const std::optional<std::wstring> parentKey = TryMakePathKey(capabilities->pathIdentity.value(), parentPath);
        std::wstring sourceLeaf;
        if (! TryGetFileSystemLeafName(capabilities->pathIdentity.value(), operation.originalSource.native(), sourceLeaf))
        {
            result = E_INVALIDARG;
            return result;
        }
        ++providerNameQueryCount;
        const FileSystemRouteContract::ChildNameContractResult sourceName =
            FileSystemRouteContract::QueryChildNameContract(route.get(), parentPath, sourceLeaf, FILESYSTEM_RENAME, _sourcePluginId);
        providerNameArenaFallbackCount += sourceName.arenaFallbackCount;
        ++providerNameQueryCount;
        const FileSystemRouteContract::ChildNameContractResult finalName =
            FileSystemRouteContract::QueryChildNameContract(route.get(), parentPath, operation.finalLeaf, FILESYSTEM_RENAME, _sourcePluginId);
        providerNameArenaFallbackCount += finalName.arenaFallbackCount;
        const auto nameFailure = [](const FileSystemRouteContract::ChildNameContractResult& contract) noexcept
        {
            if (contract.state == FileSystemRouteContract::QueryState::Available && contract.nameStatus == FILESYSTEM_CHILD_NAME_INVALID)
            {
                return FAILED(contract.failureStatus) ? contract.failureStatus : HRESULT_FROM_WIN32(ERROR_INVALID_NAME);
            }
            return FAILED(contract.status) ? contract.status : HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        };
        if (! parentKey.has_value() || sourceName.state != FileSystemRouteContract::QueryState::Available ||
            sourceName.nameStatus != FILESYSTEM_CHILD_NAME_VALID || sourceName.collisionKey.empty())
        {
            result = ! parentKey.has_value() ? E_INVALIDARG : nameFailure(sourceName);
            return result;
        }
        if (finalName.state != FileSystemRouteContract::QueryState::Available || finalName.nameStatus != FILESYSTEM_CHILD_NAME_VALID ||
            finalName.joinedPath.empty() || finalName.collisionKey.empty())
        {
            result = nameFailure(finalName);
            return result;
        }
        if (operation.providerFinalPath.native() != finalName.joinedPath || operation.providerParentKey != parentKey.value() ||
            operation.providerSourceCollisionKey != sourceName.collisionKey || operation.providerFinalCollisionKey != finalName.collisionKey)
        {
            result = HRESULT_FROM_WIN32(ERROR_RETRY);
            return result;
        }

        FileOperations::QualifiedSourceItem source{.providerPath = operation.originalSource.native()};
        if (rename.scheduledProbed)
        {
            FileSystemOptions options{};
            InitializeFileSystemOptions(options);
            ScheduledProbedRenameSource captured;
#ifdef ENABLE_TESTS
            _dbgCallbackActiveScopeCount.fetch_add(1u, std::memory_order_relaxed);
            const auto dbgCallbackScope = wil::scope_exit([&] noexcept { _dbgCallbackActiveScopeCount.fetch_sub(1u, std::memory_order_relaxed); });
#endif
            result = probedRename->CaptureScheduledProbedRenameSource(source.providerPath.c_str(), &options, &captured.kind, captured.token.put());
            if (result != S_OK || ! captured.token || (captured.kind != FILESYSTEM_BOUND_REGULAR_FILE && captured.kind != FILESYSTEM_BOUND_DIRECTORY))
            {
                result = FAILED(result) ? result : E_UNEXPECTED;
                return result;
            }
            operation.isDirectory = captured.kind == FILESYSTEM_BOUND_DIRECTORY;
            _scheduledProbedRenameSources.push_back(std::move(captured));
        }
        else
        {
            ++bindCallCount;
            FileOperations::ObjectBindingResult ingress =
                FileOperations::BindObjectAuthority(_fileSystem.get(), source.providerPath, capabilities->pathProfileId, ingressBindFlags);
            if (ingress.state != FileOperations::ObjectBindingState::Bound)
            {
                result = FAILED(ingress.status) ? ingress.status : HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
                return result;
            }
            operation.isDirectory  = ingress.authority.kind == FILESYSTEM_BOUND_DIRECTORY;
            source.ingressSnapshot = std::move(ingress.authority.identity);
        }
        if (CancelRequestedDurable())
        {
            result = HRESULT_FROM_WIN32(ERROR_CANCELLED);
            return result;
        }
        rename.finalMappings.emplace_back(FileOperations::RenameStep{
            .source                     = std::move(source),
            .finalLeafName              = operation.finalLeaf,
            .providerJoinedPath         = finalName.joinedPath,
            .providerParentKey          = parentKey.value(),
            .providerSourceCollisionKey = sourceName.collisionKey,
            .providerCollisionKey       = finalName.collisionKey,
        });
    }

    const FileSystemCapabilitiesV2& capabilities = firstCapabilities.value();
    rename.endpoint                              = FileOperations::QualifiedEndpoint{
        .pluginId                            = _sourcePluginId,
        .instanceId                          = CanonicalInstanceId(_sourceInstanceContext),
        .profileId                           = capabilities.pathProfileId,
        .rootId                              = capabilities.rootId,
        .pathIdentity                        = capabilities.pathIdentity,
        .verificationHostReadback            = capabilities.verificationHostReadback,
        .verificationProviderBlake3Proof     = capabilities.verificationProviderBlake3Proof,
        .verificationWriterDigestProof       = capabilities.verificationWriterDigestProof,
        .verificationCapabilityCheckDeferred = capabilities.verificationCapabilityCheckDeferred,
        .cancellationAbort                   = capabilities.cancellationAbort,
        .cancellationDeadline                = capabilities.cancellationDeadline,
        .cancellationRouteClass              = capabilities.cancellationRouteClass,
        .providerWatchdogTimeoutMs           = capabilities.providerWatchdogTimeoutMs,
    };

    // Build the one immutable acyclic schedule after capability and identity qualification. The
    // same builder powers preview and direct execution; a cycle is rejected here before the plan
    // can be published or any mutation interlock can be entered.
    const FileSystemPathIdentity& pathIdentity = capabilities.pathIdentity.value();
    const HRESULT scheduleHr                   = BuildBatchRenameExecutionSchedule(pathIdentity, input.operations, rename.schedule);
    cycleCount                                 = static_cast<uint64_t>(rename.schedule.cycleOperationIndices.size());
    if (FAILED(scheduleHr))
    {
        detail = scheduleHr == HRESULT_FROM_WIN32(ERROR_CIRCULAR_DEPENDENCY) ? L"dependency-cycle" : L"invalid-schedule";
        result = scheduleHr;
        return result;
    }

    FileOperations::PlanRejectionBucket rejection = FileOperations::PlanRejectionBucket::None;
    const HRESULT validationHr                    = FileOperations::ValidatePlan(rename, &rejection);
    if (FAILED(validationHr))
    {
        Debug::Perf::EmitValue(L"fileops.plan.rejection_bucket", static_cast<uint64_t>(rejection), validationHr);
        result = validationHr;
        return result;
    }

    FileOperations::FileOperationPlanGroup plans;
    plans.emplace_back(std::move(rename));
    StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(std::move(plans)));
    detail = L"accepted";
    result = S_OK;
    return result;
}

HRESULT FolderWindow::FileOperationState::AdmitScheduledRename(
    FolderWindow::Pane sourcePane,
    const wil::com_ptr<IFileSystem>& fileSystem,
    const FileOperations::RenameOrigin origin,
    std::vector<BatchRenameExecutionOp> operations,
    std::function<void(uint64_t completedItems, uint64_t totalItems)> progressCallback,
    std::function<void(uint64_t taskId)> publishedCallback,
    uint64_t* taskIdOut,
    std::function<HRESULT()> preConsumptionDecisionGate,
    std::function<void(std::shared_ptr<const FileOperations::PreparationSnapshot>)> preparationObserver)
{
    const auto startedAt = std::chrono::steady_clock::now();
    if (taskIdOut)
    {
        *taskIdOut = 0u;
    }
    if (_completionShutdown.load(std::memory_order_acquire))
    {
        return HRESULT_FROM_WIN32(ERROR_SHUTDOWN_IN_PROGRESS);
    }
    if (_owner.IsFileOperationsExitPending())
    {
        Debug::Warning(L"File Operations refused a new rename admission because {} is pending.", _owner.FileOperationsExitPendingReason());
        return FolderWindow::kFileOperationRefusedForPendingExit;
    }
    if (! fileSystem)
    {
        return E_POINTER;
    }
    if (operations.empty())
    {
        return S_FALSE;
    }
    if (origin != FileOperations::RenameOrigin::BatchRename && origin != FileOperations::RenameOrigin::ChangeCase)
    {
        return E_INVALIDARG;
    }

    const FolderWindow::PaneState& sourceState = sourcePane == FolderWindow::Pane::Left ? _owner._leftPane : _owner._rightPane;
    if (sourceState.fileSystem.get() != fileSystem.get() || sourceState.pluginId.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    std::vector<std::filesystem::path> sourcePaths;
    sourcePaths.reserve(operations.size());
    for (const BatchRenameExecutionOp& operation : operations)
    {
        if (operation.originalSource.empty() || operation.finalLeaf.empty())
        {
            return E_INVALIDARG;
        }
        sourcePaths.push_back(operation.originalSource);
    }

    const FileOperations::ExecutionMode planExecutionMode =
        ShouldQueueNewTask() ? FileOperations::ExecutionMode::Queue : FileOperations::ExecutionMode::Parallel;
    const uint64_t uiCaptureUs = Debug::Perf::ElapsedUs(startedAt);
    uint64_t admittedTaskId    = 0u;
    {
        std::scoped_lock lock(_mutex);
        admittedTaskId = _nextTaskId++;
    }

    const ULONGLONG presentationAdmissionTick = TaskPresentationNowTick();
    auto task                                 = std::make_unique<Task>(*this);
    task->_taskId                             = admittedTaskId;
    task->_admissionKey.store(admittedTaskId, std::memory_order_release);
    task->_queueOrderKey.store(admittedTaskId, std::memory_order_release);
    task->_operation             = FILESYSTEM_RENAME;
    task->_executionMode         = ExecutionMode::PerItem;
    task->_sourcePane            = sourcePane;
    task->_sourcePluginId        = sourceState.pluginId;
    task->_sourcePluginShortId   = sourceState.pluginShortId;
    task->_sourceInstanceContext = sourceState.instanceContext;
    task->_fileSystem            = fileSystem;
    task->_sourcePaths           = std::move(sourcePaths);
    task->_waitForOthers.store(planExecutionMode == FileOperations::ExecutionMode::Queue, std::memory_order_release);
    task->_holdsQueuePlace.store(true, std::memory_order_release);
    task->_externalProgressCallback   = std::move(progressCallback);
    task->_preConsumptionDecisionGate = std::move(preConsumptionDecisionGate);
    task->_preparationObserver        = std::move(preparationObserver);
    task->_pendingBatchRenameAdmission.emplace(BatchRenameAdmissionInput{
        .origin        = origin,
        .operations    = std::move(operations),
        .executionMode = planExecutionMode,
        .startedAt     = startedAt,
        .uiCaptureUs   = uiCaptureUs,
    });
    task->_presentationState.store(Task::TaskPresentationState::Hidden, std::memory_order_release);
    task->_presentationDeadlineTick = presentationAdmissionTick > std::numeric_limits<ULONGLONG>::max() - FileOperations::kTaskCardRevealDelayMs
                                          ? std::numeric_limits<ULONGLONG>::max()
                                          : presentationAdmissionTick + FileOperations::kTaskCardRevealDelayMs;
    task->InitializeSourceItemResultBuilders();
    task->SetWaitingInQueue(false);

    {
        const size_t itemCount = task->_sourcePaths.size();
        std::scoped_lock lock(task->_topLevelCompletionMutex);
        task->_topLevelItemKinds.assign(itemCount, Task::TopLevelItemKind::Unknown);
        task->_topLevelItemCompleted.assign(itemCount, 0u);
    }
    {
        std::scoped_lock lock(task->_progressPathMutex);
        task->_progressSourcePath = task->_sourcePaths.front().native();
    }

    Task* const rawTask      = task.get();
    const HRESULT recoveryHr = ArmCompletionRecoveryTimer();
    if (FAILED(recoveryHr))
        return recoveryHr;
    {
        std::scoped_lock lock(_mutex);
        _tasks.emplace_back(std::move(task));
    }

    try
    {
        rawTask->_thread = std::jthread([rawTask](std::stop_token stopToken) noexcept { rawTask->ThreadMain(stopToken); });
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::system_error& error)
    {
        Debug::Error(L"File Operations could not create the Batch Rename admission worker (taskId={}, code={}).", admittedTaskId, error.code().value());
        WithdrawUnstartedTask(rawTask);
        return HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_MEMORY);
    }

    RequestTaskPresentationRefresh();
    if (publishedCallback)
    {
        try
        {
            publishedCallback(admittedTaskId);
        }
        catch (const std::bad_alloc&)
        {
            // Completion registration is part of task publication. OOM is fatal by process policy;
            // never unwind with the worker permanently parked behind its release gate.
            std::terminate();
        }
    }
    const uint64_t uiRowCount = static_cast<uint64_t>(rawTask->_sourcePaths.size());
    if (taskIdOut)
    {
        *taskIdOut = admittedTaskId;
    }
    rawTask->_workerReleased.store(true, std::memory_order_release);
    rawTask->_workerReleased.notify_all();
    Debug::Perf::Emit(L"batchrename.admission.ui_capture_us", L"published", uiCaptureUs, uiRowCount, 0u, S_OK);
    Debug::Perf::Emit(L"batchrename.admission.ui_thread_us", L"published", Debug::Perf::ElapsedUs(startedAt), uiRowCount, 0u, S_OK);
    if (origin == FileOperations::RenameOrigin::ChangeCase)
    {
        Debug::Perf::Emit(L"changecase.admission.ui_thread_us", L"published", Debug::Perf::ElapsedUs(startedAt), uiRowCount, 0u, S_OK);
    }
    return S_OK;
}

HRESULT FolderWindow::FileOperationState::AdmitBatchRename(FolderWindow::Pane sourcePane,
                                                           const wil::com_ptr<IFileSystem>& fileSystem,
                                                           std::vector<BatchRenameExecutionOp> operations,
                                                           std::function<void(uint64_t completedItems, uint64_t totalItems)> progressCallback,
                                                           std::function<void(uint64_t taskId)> publishedCallback,
                                                           uint64_t* taskIdOut,
                                                           std::function<HRESULT()> preConsumptionDecisionGate,
                                                           std::function<void(std::shared_ptr<const FileOperations::PreparationSnapshot>)> preparationObserver)
{
    return AdmitScheduledRename(sourcePane,
                                fileSystem,
                                FileOperations::RenameOrigin::BatchRename,
                                std::move(operations),
                                std::move(progressCallback),
                                std::move(publishedCallback),
                                taskIdOut,
                                std::move(preConsumptionDecisionGate),
                                std::move(preparationObserver));
}

std::wstring FileOperations::BuildCreateDirectorySuggestedName(std::wstring_view baseName, unsigned int suffix)
{
    if (suffix == 0u)
    {
        return std::wstring(baseName);
    }

    return std::format(L"{} ({})", baseName, suffix);
}

namespace
{
[[nodiscard]] HRESULT CollectExistingChildNames(const wil::com_ptr<IFileSystem>& fileSystem,
                                                const std::filesystem::path& folder,
                                                std::vector<std::wstring>& outNames) noexcept
{
    outNames.clear();
    if (! fileSystem)
    {
        return E_POINTER;
    }

    wil::com_ptr_nothrow<IFilesInformation> filesInformation;
    const HRESULT hr = fileSystem->ReadDirectoryInfo(folder.c_str(), filesInformation.put());
    if (FAILED(hr))
    {
        return hr;
    }
    if (! filesInformation)
    {
        return S_OK;
    }

    unsigned long entryCount = 0u;
    RETURN_IF_FAILED(filesInformation->GetCount(&entryCount));
    if (entryCount == 0u)
    {
        return S_OK;
    }

    FileInfo* buffer = nullptr;
    RETURN_IF_FAILED(filesInformation->GetBuffer(&buffer));
    if (buffer == nullptr)
    {
        return E_POINTER;
    }

    unsigned long bufferSize = 0u;
    RETURN_IF_FAILED(filesInformation->GetBufferSize(&bufferSize));
    Common::Plugins::PackedFileInfoCursor cursor(buffer, bufferSize, entryCount);
    for (unsigned long entryIndex = 0u; entryIndex < entryCount; ++entryIndex)
    {
        const FileInfo* entry = nullptr;
        RETURN_IF_FAILED(cursor.Next(&entry));
        const size_t nameChars = static_cast<size_t>(entry->FileNameSize) / sizeof(wchar_t);
        const std::wstring_view name(entry->FileName, nameChars);
        if (name != L"." && name != L"..")
        {
            outNames.emplace_back(name);
        }
    }

    return S_OK;
}

} // namespace

HRESULT FileOperations::FindCreateDirectorySuggestedSuffix(const wil::com_ptr<IFileSystem>& fileSystem,
                                                           const std::filesystem::path& folder,
                                                           std::wstring_view defaultName,
                                                           std::wstring_view pluginId,
                                                           unsigned int firstSuffix,
                                                           unsigned int& suggestedSuffix) noexcept
{
    if (! fileSystem || folder.empty() || defaultName.empty() || pluginId.empty())
    {
        return E_INVALIDARG;
    }
    std::vector<std::wstring> existingChildNames;
    RETURN_IF_FAILED(CollectExistingChildNames(fileSystem, folder, existingChildNames));
    wil::com_ptr_nothrow<IFileSystemRouteCapabilities> route;
    const HRESULT routeHr = fileSystem->QueryInterface(__uuidof(IFileSystemRouteCapabilities), route.put_void());
    if (FAILED(routeHr) || ! route)
    {
        return FAILED(routeHr) ? routeHr : E_NOINTERFACE;
    }

    std::unordered_set<std::wstring> existingKeys;
    existingKeys.reserve(existingChildNames.size());
    for (const std::wstring& existingName : existingChildNames)
    {
        // Existing names only need their provider collision key. A child the provider cannot key
        // (a legacy name outside the provider's own rules) cannot collide with a provider-valid
        // candidate, so it is skipped instead of blocking the command for the whole folder.
        const FileSystemRouteContract::StringResult existing =
            FileSystemRouteContract::QueryChildNameCollisionKey(route.get(), folder.native(), existingName, FILESYSTEM_CREATE_DIRECTORY);
        if (existing.state == FileSystemRouteContract::QueryState::Available && ! existing.value.empty())
        {
            existingKeys.insert(existing.value);
        }
    }

    for (unsigned int suffix = firstSuffix; suffix < 10000u; ++suffix)
    {
        std::wstring candidate = FileOperations::BuildCreateDirectorySuggestedName(defaultName, suffix);
        const FileSystemRouteContract::ChildNameContractResult candidateContract =
            FileSystemRouteContract::QueryChildNameContract(route.get(), folder.native(), candidate, FILESYSTEM_CREATE_DIRECTORY, pluginId);
        if (candidateContract.state == FileSystemRouteContract::QueryState::Available && candidateContract.nameStatus == FILESYSTEM_CHILD_NAME_INVALID)
        {
            continue;
        }
        if (candidateContract.state != FileSystemRouteContract::QueryState::Available || candidateContract.nameStatus != FILESYSTEM_CHILD_NAME_VALID ||
            candidateContract.collisionKey.empty())
        {
            return FAILED(candidateContract.status) ? candidateContract.status : HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        }
        if (! existingKeys.contains(candidateContract.collisionKey))
        {
            suggestedSuffix = suffix;
            return S_OK;
        }
    }

    return HRESULT_FROM_WIN32(ERROR_TOO_MANY_NAMES);
}

HRESULT FolderWindow::FileOperationState::AdmitCreateDirectory(FolderWindow::Pane sourcePane,
                                                               const wil::com_ptr<IFileSystem>& fileSystem,
                                                               std::wstring pluginId,
                                                               std::wstring pluginShortId,
                                                               std::wstring instanceContext,
                                                               CreateDirectoryRequest request)
{
    const auto startedAt = std::chrono::steady_clock::now();
    if (_completionShutdown.load(std::memory_order_acquire))
        return HRESULT_FROM_WIN32(ERROR_SHUTDOWN_IN_PROGRESS);
    if (_owner.IsFileOperationsExitPending())
        return FolderWindow::kFileOperationRefusedForPendingExit;
    if (! fileSystem || pluginId.empty() || request.parent.empty() || request.name.empty())
        return E_INVALIDARG;

    request.executionMode = ShouldQueueNewTask() ? FileOperations::ExecutionMode::Queue : FileOperations::ExecutionMode::Parallel;
    auto task             = std::make_unique<Task>(*this);
    {
        std::scoped_lock lock(_mutex);
        task->_taskId = _nextTaskId++;
    }
    const uint64_t id = task->_taskId;
    task->_admissionKey.store(id, std::memory_order_release);
    task->_queueOrderKey.store(id, std::memory_order_release);
    task->_operation             = FILESYSTEM_CREATE_DIRECTORY;
    task->_executionMode         = ExecutionMode::PerItem;
    task->_sourcePane            = sourcePane;
    task->_sourcePluginId        = std::move(pluginId);
    task->_sourcePluginShortId   = std::move(pluginShortId);
    task->_sourceInstanceContext = std::move(instanceContext);
    task->_fileSystem            = fileSystem;
    task->_sourcePaths.push_back(request.parent);
    task->_waitForOthers.store(request.executionMode == FileOperations::ExecutionMode::Queue, std::memory_order_release);
    task->_holdsQueuePlace.store(true, std::memory_order_release);
    task->_createDirectoryRequest = std::move(request);
    task->_progressSourcePath     = task->_sourcePaths.front().native();
    task->_topLevelItemKinds.assign(1u, Task::TopLevelItemKind::Folder);
    task->_topLevelItemCompleted.assign(1u, 0u);
    task->_plannedTopLevelFolders = 1u;
    const ULONGLONG now           = TaskPresentationNowTick();
    task->_presentationState.store(Task::TaskPresentationState::Hidden, std::memory_order_release);
    task->_presentationDeadlineTick = now > std::numeric_limits<ULONGLONG>::max() - FileOperations::kTaskCardRevealDelayMs
                                          ? std::numeric_limits<ULONGLONG>::max()
                                          : now + FileOperations::kTaskCardRevealDelayMs;
    task->InitializeSourceItemResultBuilders();

    const HRESULT status = PublishPreparingTask(std::move(task), L"Create Folder");
    if (SUCCEEDED(status))
        Debug::Perf::Emit(L"fileops.create_directory.admission.ui_thread_us", L"published", Debug::Perf::ElapsedUs(startedAt), 1u, 0u, status);
    return status;
}

HRESULT FolderWindow::FileOperationState::PublishPreparingTask(std::unique_ptr<Task> task, std::wstring_view operation)
{
    const HRESULT recoveryHr = ArmCompletionRecoveryTimer();
    if (FAILED(recoveryHr))
        return recoveryHr;
    Task* const published = task.get();
    const uint64_t id     = task->_taskId;
    {
        std::scoped_lock lock(_mutex);
        _tasks.emplace_back(std::move(task));
    }
    try
    {
        published->_thread = std::jthread([published](std::stop_token token) noexcept { published->ThreadMain(token); });
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::system_error& error)
    {
        // Thread creation may fail before there is a worker to publish a completion.
        Debug::Error(L"File Operations could not start the {} worker (taskId={}, code={}).", operation, id, error.code().value());
        WithdrawUnstartedTask(published);
        return HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_MEMORY);
    }
    RequestTaskPresentationRefresh();
    published->_workerReleased.store(true, std::memory_order_release);
    published->_workerReleased.notify_all();
    return S_OK;
}

HRESULT FolderWindow::FileOperationState::AdmitArchiveTask(FolderWindow::Pane sourcePane,
                                                           const wil::com_ptr<IFileSystem>& fileSystem,
                                                           std::wstring pluginId,
                                                           std::wstring pluginShortId,
                                                           std::wstring instanceContext,
                                                           std::vector<std::filesystem::path> sources,
                                                           std::shared_ptr<FileOperations::ArchiveTaskState> archive,
                                                           uint64_t& taskId)
{
    taskId = 0u;
    if (_completionShutdown.load(std::memory_order_acquire))
        return HRESULT_FROM_WIN32(ERROR_SHUTDOWN_IN_PROGRESS);
    if (_owner.IsFileOperationsExitPending())
        return FolderWindow::kFileOperationRefusedForPendingExit;
    if (! fileSystem || ! OrdinalString::EqualsNoCase(pluginId, L"builtin/file-system") || sources.empty() || ! archive ||
        ! FileOperations::IsArchiveTaskOperation(archive->request.operation) || archive->request.targetPath.empty())
        return E_INVALIDARG;

    auto task = std::make_unique<Task>(*this);
    {
        std::scoped_lock lock(_mutex);
        task->_taskId = _nextTaskId++;
    }
    const uint64_t id = task->_taskId;
    task->_admissionKey.store(id, std::memory_order_release);
    task->_queueOrderKey.store(id, std::memory_order_release);
    task->_operation               = archive->request.operation;
    task->_sourcePane              = sourcePane;
    task->_sourcePluginId          = std::move(pluginId);
    task->_sourcePluginShortId     = std::move(pluginShortId);
    task->_sourceInstanceContext   = std::move(instanceContext);
    task->_fileSystem              = fileSystem;
    task->_sourcePaths             = std::move(sources);
    task->_progressSourcePath      = task->_sourcePaths.front().native();
    task->_progressDestinationPath = archive->request.targetPath.native();
    task->_waitForOthers.store(ShouldQueueNewTask(), std::memory_order_release);
    task->_holdsQueuePlace.store(true, std::memory_order_release);

    AdmissionDestinationInputs destination{};
    const bool packing = task->_operation == FileOperations::kPackArchiveOperation;
    destination.folder = packing ? archive->request.targetPath.parent_path() : archive->request.targetPath;
    task->InitializeAdmissionInputs({}, std::move(destination));
    task->_archiveTask = std::move(archive);
    task->InitializeSourceItemResultBuilders();
    const ULONGLONG now = TaskPresentationNowTick();
    task->_presentationState.store(Task::TaskPresentationState::Hidden, std::memory_order_release);
    task->_presentationDeadlineTick = now > std::numeric_limits<ULONGLONG>::max() - FileOperations::kTaskCardRevealDelayMs
                                          ? std::numeric_limits<ULONGLONG>::max()
                                          : now + FileOperations::kTaskCardRevealDelayMs;

    RETURN_IF_FAILED(PublishPreparingTask(std::move(task), packing ? L"Pack" : L"Unpack"));
    taskId = id;
    return S_OK;
}

HRESULT FolderWindow::FileOperationState::Task::PrepareArchiveTaskAdmission() noexcept
{
    if (! _archiveTask)
        return E_UNEXPECTED;
    const auto& request = _archiveTask->request;
    const auto qualify  = [&](std::wstring_view path, bool destination, FileOperations::QualifiedEndpoint& endpoint) noexcept -> HRESULT
    {
        if (CancelRequestedDurable())
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        const auto capabilities = TryGetCapabilities(_fileSystem.get(), path, FILESYSTEM_COPY, _sourcePluginId);
        if (! capabilities.has_value() || ! HasStablePathIdentity(capabilities.value()) || ! HasContainedCancellationRoute(capabilities.value()) ||
            capabilities->rootId.empty() || (destination ? ! capabilities->write : ! capabilities->read))
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        endpoint = FileOperations::QualifiedEndpoint{
            .pluginId                  = _sourcePluginId,
            .instanceId                = CanonicalInstanceId(_sourceInstanceContext),
            .profileId                 = capabilities->pathProfileId,
            .rootId                    = capabilities->rootId,
            .pathIdentity              = capabilities->pathIdentity,
            .cancellationAbort         = capabilities->cancellationAbort,
            .cancellationDeadline      = capabilities->cancellationDeadline,
            .cancellationRouteClass    = capabilities->cancellationRouteClass,
            .providerWatchdogTimeoutMs = capabilities->providerWatchdogTimeoutMs,
        };
        return S_OK;
    };

    FileOperations::ArchiveTaskAdmission plan{};
    plan.operation  = request.operation;
    plan.targetPath = request.targetPath;
    plan.options.executionMode =
        _waitForOthers.load(std::memory_order_acquire) ? FileOperations::ExecutionMode::Queue : FileOperations::ExecutionMode::Parallel;
    RETURN_IF_FAILED(qualify(plan.targetPath.native(), true, plan.endpoint));
    plan.selectedItems.reserve(_sourcePaths.size());
    for (const std::filesystem::path& path : _sourcePaths)
    {
        FileOperations::ArchiveTaskSource source{};
        source.providerPath = path.native();
        RETURN_IF_FAILED(qualify(source.providerPath, false, source.endpoint));
        plan.selectedItems.push_back(std::move(source));
    }
    FileOperations::FileOperationPlanGroup plans;
    plans.emplace_back(std::move(plan));
    StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(std::move(plans)));
    return S_OK;
}

HRESULT FolderWindow::FileOperationState::Task::PrepareCreateDirectoryAdmission() noexcept
{
    if (! _createDirectoryRequest || ! _state)
        return E_UNEXPECTED;
    const auto& request = _createDirectoryRequest.value();
    FileOperations::CreateDirectoryAdmission plan{};
    RETURN_IF_FAILED(_state->QualifyCreateDirectory(_fileSystem, _sourcePluginId, _sourceInstanceContext, request.parent, request.name, plan));
    plan.options.executionMode = request.executionMode;
    FileOperations::FileOperationPlanGroup plans;
    plans.emplace_back(std::move(plan));
    StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(std::move(plans)));
    return S_OK;
}

HRESULT FolderWindow::FileOperationState::Task::RevalidateMoveConfirmationEndpoints(const FileOperations::FileOperationPlanGroup& plans) noexcept
{
    if (! _copyOnlyMoveDisclosed)
        return S_OK;

    Debug::Perf::Scope perf(L"FileOps.Move.ConfirmedEndpointsRecheckUs");
    uint64_t sourcesChecked = 0u;
    const auto finish       = [&](HRESULT status) noexcept
    {
        perf.SetValue0(sourcesChecked);
        perf.SetHr(status);
        return status;
    };
    constexpr HRESULT canceled = HRESULT_FROM_WIN32(ERROR_CANCELLED);
    constexpr HRESULT changed  = HRESULT_FROM_WIN32(ERROR_FILE_INVALID);
    const auto matchesEndpoint = [](const FileSystemRouteContract::QueryResult& route, const FileOperations::QualifiedEndpoint& endpoint) noexcept
    {
        return route.state == FileSystemRouteContract::QueryState::Available && route.snapshot.rootId == endpoint.rootId &&
               route.snapshot.pathProfileId == endpoint.profileId && route.snapshot.pathIdentity.has_value() && endpoint.pathIdentity.has_value() &&
               SamePathIdentityContract(route.snapshot.pathIdentity.value(), endpoint.pathIdentity.value());
    };

    const auto* firstTransfer = std::get_if<FileOperations::TransferPlan>(&plans.front());
    const auto selected       = LoadSelectedAdmission();
    if (! firstTransfer || ! selected || ! selected->destination)
        return finish(E_UNEXPECTED);
    if (CancelRequestedDurable())
        return finish(canceled);

    const std::wstring& destinationPath      = firstTransfer->destination.providerFolderPath;
    IFileSystem* const destinationFileSystem = selected->destination->fileSystem ? selected->destination->fileSystem.get() : _fileSystem.get();
    const auto destinationRoute =
        FileSystemRouteContract::Query(destinationFileSystem, destinationPath, FILESYSTEM_MOVE, firstTransfer->destinationEndpoint.pluginId);
    if (CancelRequestedDurable())
        return finish(canceled);

    // Every transfer in this consent shares the captured destination. Recheck it once,
    // then recheck the root of each selected item using the captured provider instances.
    for (const FileOperations::FileOperationPlan& plan : plans)
    {
        const auto* transfer = std::get_if<FileOperations::TransferPlan>(&plan);
        if (! transfer || transfer->destination.providerFolderPath != destinationPath)
            return finish(E_UNEXPECTED);
        if (! matchesEndpoint(destinationRoute, transfer->destinationEndpoint))
        {
            LogDiagnostic(DiagnosticSeverity::Error,
                          changed,
                          L"identity.destinationChanged",
                          LocalizedDiagnosticText{IDS_FILEOPS_DIAG_DESTINATION_CHANGED},
                          {},
                          destinationPath);
            return finish(changed);
        }
        for (const FileOperations::QualifiedSourceItem& item : transfer->selectedItems)
        {
            const auto sourceRoute = FileSystemRouteContract::Query(_fileSystem.get(), item.providerPath, FILESYSTEM_MOVE, transfer->sourceEndpoint.pluginId);
            ++sourcesChecked;
            if (CancelRequestedDurable())
                return finish(canceled);
            if (! matchesEndpoint(sourceRoute, transfer->sourceEndpoint))
            {
                LogDiagnostic(DiagnosticSeverity::Error,
                              changed,
                              L"identity.sourceChanged",
                              LocalizedDiagnosticText{IDS_FILEOPS_DIAG_SOURCE_CHANGED},
                              item.providerPath,
                              destinationPath);
                return finish(changed);
            }
        }
    }
    return finish(S_OK);
}

HRESULT FolderWindow::FileOperationState::QualifyCreateDirectory(const wil::com_ptr<IFileSystem>& fileSystem,
                                                                 std::wstring_view pluginId,
                                                                 std::wstring_view instanceContext,
                                                                 const std::filesystem::path& providerParentPath,
                                                                 std::wstring_view leafName,
                                                                 FileOperations::CreateDirectoryAdmission& admissionOut) noexcept
{
    const auto startedAt     = std::chrono::steady_clock::now();
    HRESULT result           = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    std::wstring_view detail = L"rejected";
    const auto emitAdmission = wil::scope_exit([&]() noexcept {
        Debug::Perf::Emit(L"fileops.create_directory.admit_us", detail, Debug::Perf::ElapsedUs(startedAt), 1u, static_cast<uint64_t>(leafName.size()), result);
    });

    admissionOut = {};
    if (! fileSystem || pluginId.empty() || providerParentPath.empty() || leafName.empty() || leafName == L"." || leafName == L"..")
    {
        result = E_INVALIDARG;
        return result;
    }

    const std::optional<FileSystemCapabilitiesV2> parentCapabilities =
        TryGetCapabilities(fileSystem.get(), providerParentPath.native(), FILESYSTEM_CREATE_DIRECTORY, pluginId);
    if (! parentCapabilities.has_value() || ! parentCapabilities->createDirectoryOperation || ! HasStablePathIdentity(parentCapabilities.value()) ||
        ! HasContainedCancellationRoute(parentCapabilities.value()) || parentCapabilities->rootId.empty())
    {
        return result;
    }

    const FileSystemPathIdentity& parentIdentity = parentCapabilities->pathIdentity.value();
    const FileSystemRouteContract::ChildNameContractResult nameContract =
        FileSystemRouteContract::QueryChildNameContract(fileSystem.get(), providerParentPath.native(), leafName, FILESYSTEM_CREATE_DIRECTORY, pluginId);
    if (nameContract.state != FileSystemRouteContract::QueryState::Available || nameContract.nameStatus != FILESYSTEM_CHILD_NAME_VALID)
    {
        result = nameContract.state == FileSystemRouteContract::QueryState::Available && FAILED(nameContract.failureStatus)
                     ? nameContract.failureStatus
                     : (FAILED(nameContract.status) ? nameContract.status : HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));
        return result;
    }
    const std::wstring& candidatePath = nameContract.joinedPath;

    const std::optional<FileSystemCapabilitiesV2> candidateCapabilities =
        TryGetCapabilities(fileSystem.get(), candidatePath, FILESYSTEM_CREATE_DIRECTORY, pluginId);
    if (! candidateCapabilities.has_value() || ! candidateCapabilities->createDirectoryOperation || ! HasStablePathIdentity(candidateCapabilities.value()) ||
        ! HasContainedCancellationRoute(candidateCapabilities.value()) || candidateCapabilities->rootId.empty() ||
        candidateCapabilities->pathProfileId != parentCapabilities->pathProfileId || candidateCapabilities->rootId != parentCapabilities->rootId ||
        ! SamePathIdentityContract(candidateCapabilities->pathIdentity.value(), parentIdentity))
    {
        return result;
    }

    std::wstring derivedParent;
    std::wstring derivedLeaf;
    if (! TryGetFileSystemParentPath(candidateCapabilities->pathIdentity.value(), candidatePath, derivedParent) ||
        ! EquivalentPath(candidateCapabilities->pathIdentity.value(), derivedParent, providerParentPath.native()) ||
        ! TryGetFileSystemLeafName(candidateCapabilities->pathIdentity.value(), candidatePath, derivedLeaf) ||
        ! EquivalentComponent(candidateCapabilities->pathIdentity.value(), derivedLeaf, leafName))
    {
        result = HRESULT_FROM_WIN32(ERROR_INVALID_NAME);
        return result;
    }

    const bool localEndpoint = NavigationLocation::EqualsNoCase(pluginId, L"builtin/file-system");

    admissionOut.endpoint = FileOperations::QualifiedEndpoint{
        .pluginId                            = std::wstring(pluginId),
        .instanceId                          = CanonicalInstanceId(instanceContext),
        .profileId                           = candidateCapabilities->pathProfileId,
        .rootId                              = candidateCapabilities->rootId,
        .pathIdentity                        = candidateCapabilities->pathIdentity,
        .verificationHostReadback            = candidateCapabilities->verificationHostReadback,
        .verificationProviderBlake3Proof     = candidateCapabilities->verificationProviderBlake3Proof,
        .verificationWriterDigestProof       = candidateCapabilities->verificationWriterDigestProof,
        .verificationCapabilityCheckDeferred = candidateCapabilities->verificationCapabilityCheckDeferred,
        .cancellationAbort                   = candidateCapabilities->cancellationAbort,
        .cancellationDeadline                = candidateCapabilities->cancellationDeadline,
        .cancellationRouteClass              = candidateCapabilities->cancellationRouteClass,
        .providerWatchdogTimeoutMs           = candidateCapabilities->providerWatchdogTimeoutMs,
    };
    admissionOut.providerParentPath       = providerParentPath;
    admissionOut.candidateProviderPath    = std::filesystem::path(candidatePath);
    admissionOut.providerCollisionKey     = nameContract.collisionKey;
    admissionOut.allowLocalNativeFallback = localEndpoint;
    result                                = S_OK;
    detail                                = localEndpoint ? L"accepted-local" : L"accepted-provider";
    return result;
}

HRESULT FolderWindow::StartFileOperationFromFolderView(Pane pane,
                                                       FolderView::FileOperationRequest request,
                                                       const FileOperations::ArchiveCleanupReceipt* archiveCleanup) noexcept
{
    // Drop, paste, pane-menu and inline-rename requests are refused before any prompt or clipboard use.
    if (RefuseFileOperationForPendingExit(pane, request.operation))
    {
        return kFileOperationRefusedForPendingExit;
    }

    PaneState& destinationState = pane == Pane::Left ? _leftPane : _rightPane;
    if (! destinationState.fileSystem)
    {
        return E_POINTER;
    }

    EnsureFileOperations();
    if (! _fileOperations)
    {
        return E_FAIL;
    }

    if (request.operation == FILESYSTEM_RENAME)
    {
        if (request.origin != FolderView::FileOperationRequest::Origin::InlineF2 || request.sourcePaths.size() != 1u || ! request.renameLeafName.has_value() ||
            request.renameLeafName->empty() || request.destinationFolder.has_value() || request.moveClipboardSequence.has_value() ||
            request.preWorkerReleaseBarrier)
        {
            return E_INVALIDARG;
        }

        const std::filesystem::path sourcePath = std::move(request.sourcePaths.front());
        const std::wstring finalLeafName       = std::move(request.renameLeafName.value());
        std::filesystem::path providerParentPath;
        uint64_t taskId = 0u;
        const FileOperationPromptDispatchScope promptDispatch(*this);
        const HRESULT startHr = _fileOperations->AdmitInlineRename(pane, destinationState.fileSystem, sourcePath, finalLeafName, &taskId, &providerParentPath);
        if (SUCCEEDED(startHr) && taskId != 0u)
        {
            std::function<void(HRESULT)> requestCompletion = std::move(request.completionCallback);
            _fileOperationRequestCompletionCallbacks.insert_or_assign(
                taskId,
                [this, pane, providerParentPath, finalLeafName, completion = std::move(requestCompletion)](const FileOperationCompletedEvent& event) mutable
            {
                const auto renamed = std::ranges::find_if(event.itemOutcomes,
                                                          [](const FileOperationItemOutcome& outcome) noexcept
                {
                    return outcome.sourceIndex == 0u && outcome.publication == FileOperations::PublicationState::Published &&
                           outcome.sourceDisposition == FileOperations::SourceDisposition::Removed &&
                           outcome.completion == FileOperations::ItemCompletion::Completed;
                });
                if (SUCCEEDED(event.hr) && renamed != event.itemOutcomes.end())
                {
                    PaneState& state = pane == Pane::Left ? _leftPane : _rightPane;
                    state.folderView.RememberFocusedItemForFolder(providerParentPath, finalLeafName);
                }
                if (completion)
                {
                    completion(event.hr);
                }
            });
        }
        return startHr;
    }

    const bool isCopyMove = request.operation == FILESYSTEM_COPY || request.operation == FILESYSTEM_MOVE;
    if (request.sourcePaths.empty())
    {
        return S_FALSE;
    }

    Pane sourcePane                              = pane;
    std::optional<Pane> destinationPane          = std::nullopt;
    wil::com_ptr_nothrow<IFileSystem> fileSystem = destinationState.fileSystem;
    wil::com_ptr_nothrow<IFileSystem> destinationFileSystem;
    std::wstring sourcePluginIdOverride;
    std::wstring sourcePluginShortIdOverride;
    std::optional<std::wstring> sourceInstanceIdOverride;

    if (request.origin == FolderView::FileOperationRequest::Origin::MoveFolderPicker)
    {
        if (request.operation != FILESYSTEM_MOVE || ! request.destinationFolder.has_value() || ! request.destinationFolder->is_absolute())
        {
            return E_INVALIDARG;
        }

        // The Shell picker returns a Windows directory. The originating pane supplied the sources.
        if (! NavigationLocation::EqualsNoCase(destinationState.pluginId, L"builtin/file-system"))
        {
            const auto* localEntry = FileSystemPluginManager::GetInstance().FindPluginById(L"builtin/file-system");
            if (! localEntry || ! localEntry->fileSystem || localEntry->disabled || ! localEntry->loadable || localEntry->shortId.empty())
            {
                return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            }
            if (! CanCrossFileSystemCopyMove(fileSystem.get(),
                                             request.sourcePaths.front().native(),
                                             destinationState.pluginId,
                                             localEntry->fileSystem.get(),
                                             request.destinationFolder->native(),
                                             localEntry->id,
                                             FILESYSTEM_MOVE))
            {
                return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            }
            destinationFileSystem = localEntry->fileSystem;
        }
    }
    else if (isCopyMove && ! request.sourceContextSpecified &&
             CompareStringOrdinal(destinationState.pluginId.c_str(), -1, L"builtin/file-system", -1, TRUE) != CSTR_EQUAL)
    {
        const FileSystemPluginManager::PluginEntry* localEntry = FileSystemPluginManager::GetInstance().FindPluginById(L"builtin/file-system");
        if (! localEntry || ! localEntry->fileSystem || localEntry->disabled || ! localEntry->loadable || localEntry->shortId.empty())
        {
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        }

        const std::filesystem::path destinationCapabilityPath =
            request.destinationFolder.value_or(destinationState.folderView.GetFolderPath().value_or(std::filesystem::path{}));
        if (destinationCapabilityPath.empty() || ! CanCrossFileSystemCopyMove(localEntry->fileSystem.get(),
                                                                              request.sourcePaths.front().native(),
                                                                              localEntry->id,
                                                                              destinationState.fileSystem.get(),
                                                                              destinationCapabilityPath.native(),
                                                                              destinationState.pluginId,
                                                                              request.operation))
        {
            destinationState.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation,
                                                         FolderView::OverlaySeverity::Error,
                                                         LoadStringResource(nullptr, IDS_CAPTION_ERROR),
                                                         LoadStringResource(nullptr, IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS));
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        }

        fileSystem                  = localEntry->fileSystem;
        destinationFileSystem       = destinationState.fileSystem;
        destinationPane             = pane;
        sourcePluginIdOverride      = localEntry->id;
        sourcePluginShortIdOverride = localEntry->shortId;
        sourceInstanceIdOverride    = std::wstring{};
    }

    if (isCopyMove && request.sourceContextSpecified)
    {
        const auto contextMatches = [&](const PaneState& paneState) noexcept -> bool
        {
            return CompareStringOrdinal(paneState.pluginId.c_str(), -1, request.sourcePluginId.c_str(), -1, TRUE) == CSTR_EQUAL &&
                   NavigationLocation::EqualsNoCase(paneState.instanceContext, request.sourceInstanceContext);
        };

        const bool leftMatches  = contextMatches(_leftPane);
        const bool rightMatches = contextMatches(_rightPane);

        if (leftMatches ^ rightMatches)
        {
            sourcePane = leftMatches ? Pane::Left : Pane::Right;
        }
        else if (leftMatches && rightMatches)
        {
            const auto capabilities =
                TryGetCapabilities(_leftPane.fileSystem.get(), request.sourcePaths.front().native(), request.operation, request.sourcePluginId);
            if (! capabilities.has_value() || ! HasStablePathIdentity(capabilities.value()))
            {
                return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            }
            const FileSystemPathIdentity& identity = capabilities->pathIdentity.value();
            const auto selectsFromPane             = [&](const PaneState& state) noexcept
            {
                const auto folder = state.folderView.GetFolderPath();
                return folder.has_value() && std::ranges::all_of(request.sourcePaths,
                                                                 [&](const std::filesystem::path& path) noexcept
                {
                    std::wstring parent;
                    return TryGetFileSystemParentPath(identity, path.native(), parent) && EquivalentPath(identity, folder->native(), parent);
                });
            };
            const bool fromLeft  = selectsFromPane(_leftPane);
            const bool fromRight = selectsFromPane(_rightPane);
            // Local is instantiated per pane. Its matching contexts still address one Windows namespace.
            const bool sameNamespace =
                _leftPane.fileSystem.get() == _rightPane.fileSystem.get() || NavigationLocation::EqualsNoCase(request.sourcePluginId, L"builtin/file-system");
            if (fromLeft != fromRight)
            {
                sourcePane = fromLeft ? Pane::Left : Pane::Right;
            }
            else if (! fromLeft || ! sameNamespace)
            {
                return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            }
        }
        else
        {
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        }

        if (sourcePane != pane)
        {
            PaneState& sourceState = sourcePane == Pane::Left ? _leftPane : _rightPane;
            if (! sourceState.fileSystem)
            {
                return E_POINTER;
            }

            if (! SanityCheckBothPanes(sourceState, destinationState, request.operation))
            {
                return E_FAIL;
            }

            fileSystem      = sourceState.fileSystem;
            destinationPane = pane;

            const bool contextSame = CompareStringOrdinal(sourceState.pluginId.c_str(), -1, destinationState.pluginId.c_str(), -1, TRUE) == CSTR_EQUAL &&
                                     NavigationLocation::EqualsNoCase(sourceState.instanceContext, destinationState.instanceContext);
            destinationFileSystem  = contextSame ? nullptr : destinationState.fileSystem;
        }
    }

    const std::wstring& sourcePluginIdForGate =
        sourcePluginIdOverride.empty() ? (sourcePane == Pane::Left ? _leftPane.pluginId : _rightPane.pluginId) : sourcePluginIdOverride;
    if (! destinationFileSystem && ! CanSameFileSystemOperationFromCapabilities(
                                       fileSystem.get(), request.sourcePaths.front().native(), request.operation, sourcePluginIdForGate, request.flags))
    {
        Debug::Error(L"FolderWindow::StartFileOperationFromFolderView provider rejected same-filesystem operation plugin:{} op:{}.",
                     sourcePluginIdForGate,
                     static_cast<unsigned int>(request.operation));
        destinationState.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation,
                                                     FolderView::OverlaySeverity::Error,
                                                     LoadStringResource(nullptr, IDS_CAPTION_ERROR),
                                                     LoadStringResource(nullptr, IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS));
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const bool waitForOthers                = _fileOperations->ShouldQueueNewTask();
    std::filesystem::path destinationFolder = request.destinationFolder.value_or(std::filesystem::path{});
    PaneState& sourceStateForFocus          = sourcePane == Pane::Left ? _leftPane : _rightPane;
    const bool tracksRemovalFocus           = request.operation == FILESYSTEM_DELETE || request.operation == FILESYSTEM_MOVE;
    const std::optional<FileSystemPathIdentity> removalPathIdentity =
        tracksRemovalFocus ? TryGetStablePathIdentity(fileSystem.get(), request.sourcePaths.front().native(), sourcePluginIdForGate) : std::nullopt;
    const uint64_t removalFocusToken =
        removalPathIdentity.has_value() ? sourceStateForFocus.folderView.BeginRemovalFocusTracking(request.sourcePaths, removalPathIdentity.value()) : 0u;
    std::function<void(HRESULT)> requestCompletion  = std::move(request.completionCallback);
    const FileOperations::DeleteOrigin deleteOrigin = [&]() noexcept
    {
        switch (request.origin)
        {
            case FolderView::FileOperationRequest::Origin::PackCleanup: return FileOperations::DeleteOrigin::PackCleanup;
            case FolderView::FileOperationRequest::Origin::UnpackCleanup: return FileOperations::DeleteOrigin::UnpackCleanup;
            case FolderView::FileOperationRequest::Origin::PaneCommand:
            case FolderView::FileOperationRequest::Origin::MoveFolderPicker:
            case FolderView::FileOperationRequest::Origin::ClipboardPaste:
            case FolderView::FileOperationRequest::Origin::InternalDrop:
            case FolderView::FileOperationRequest::Origin::ExternalDrop: return FileOperations::DeleteOrigin::PaneCommand;
            case FolderView::FileOperationRequest::Origin::InlineF2: return FileOperations::DeleteOrigin::PaneCommand;
        }
        return FileOperations::DeleteOrigin::PaneCommand;
    }();
    const std::optional<FileOperations::ConsentKind> capturedConsentKind =
        request.archiveDeleteAfterConfirmed ? std::optional<FileOperations::ConsentKind>{FileOperations::ConsentKind::ArchiveDeleteAfter} : std::nullopt;
    uint64_t taskId = 0;
    const FileOperationPromptDispatchScope promptDispatch(*this);
    HRESULT startHr = _fileOperations->AdmitOperation(request.operation,
                                                      sourcePane,
                                                      destinationPane,
                                                      fileSystem,
                                                      std::move(request.sourcePaths),
                                                      std::move(destinationFolder),
                                                      request.flags,
                                                      waitForOthers,
                                                      0,
                                                      std::nullopt,
                                                      WantsOperationConfirmation(_settings, request.operation, request.origin),
                                                      std::move(destinationFileSystem),
                                                      &taskId,
                                                      {},
                                                      {},
                                                      std::move(sourcePluginIdOverride),
                                                      std::move(sourcePluginShortIdOverride),
                                                      std::move(sourceInstanceIdOverride),
                                                      deleteOrigin,
                                                      capturedConsentKind,
                                                      request.moveClipboardSequence,
                                                      std::move(request.preWorkerReleaseBarrier),
                                                      {},
                                                      {},
                                                      archiveCleanup);
    if (SUCCEEDED(startHr) && taskId != 0u && (removalFocusToken != 0u || requestCompletion))
    {
        _fileOperationRequestCompletionCallbacks.insert_or_assign(
            taskId,
            [this, sourcePane, removalFocusToken, completion = std::move(requestCompletion)](const FileOperationCompletedEvent& event) mutable
        {
            PaneState& sourceState                                         = sourcePane == Pane::Left ? _leftPane : _rightPane;
            const std::vector<FolderView::RemovalDisposition> dispositions = BuildDenseRemovedSourceDispositions(event);
            sourceState.folderView.CompleteRemovalFocusTracking(removalFocusToken, dispositions);
            if (completion)
            {
                completion(event.hr);
            }
        });
    }
    else
    {
        sourceStateForFocus.folderView.CompleteRemovalFocusTracking(removalFocusToken, std::span<const FolderView::RemovalDisposition>{});
    }
    return startHr;
}

std::optional<FolderWindow::Pane> FolderWindow::ResolveSourcePaneForResolvedPaths(std::wstring_view sourcePluginId,
                                                                                  std::wstring_view sourceInstanceContext,
                                                                                  const std::vector<std::filesystem::path>& sourcePaths) const noexcept
{
    if (sourcePluginId.empty() || sourcePaths.empty())
    {
        return std::nullopt;
    }

    const auto contextMatches = [&](const PaneState& state) noexcept -> bool
    {
        return CompareStringOrdinal(state.pluginId.c_str(), -1, sourcePluginId.data(), static_cast<int>(sourcePluginId.size()), TRUE) == CSTR_EQUAL &&
               NavigationLocation::EqualsNoCase(state.instanceContext, sourceInstanceContext);
    };

    const bool leftMatches  = contextMatches(_leftPane);
    const bool rightMatches = contextMatches(_rightPane);
    if (! leftMatches && ! rightMatches)
    {
        return std::nullopt;
    }

    const auto isSameOrUnderFolder = [](std::wstring_view folder, std::wstring_view path) noexcept -> bool
    {
        while (! folder.empty() && (folder.back() == L'\\' || folder.back() == L'/'))
        {
            folder.remove_suffix(1);
        }
        if (folder.empty() || path.size() < folder.size())
        {
            return false;
        }

        if (! OrdinalString::StartsWithNoCase(path, folder))
        {
            return false;
        }

        return path.size() == folder.size() || path[folder.size()] == L'\\' || path[folder.size()] == L'/';
    };

    const auto pathFitsPane = [&](Pane pane) noexcept -> bool
    {
        const PaneState& state                            = pane == Pane::Left ? _leftPane : _rightPane;
        const std::optional<std::filesystem::path> folder = state.folderView.GetFolderPath();
        return folder.has_value() && isSameOrUnderFolder(folder->native(), sourcePaths.front().native());
    };

    Pane sourcePane = Pane::Left;
    if (leftMatches && rightMatches)
    {
        const Pane focusedPane = GetFocusedPane();
        if (pathFitsPane(focusedPane))
        {
            sourcePane = focusedPane;
        }
        else if (pathFitsPane(_activePane))
        {
            sourcePane = _activePane;
        }
        else if (pathFitsPane(Pane::Left))
        {
            sourcePane = Pane::Left;
        }
        else if (pathFitsPane(Pane::Right))
        {
            sourcePane = Pane::Right;
        }
        else
        {
            sourcePane = focusedPane;
        }
    }
    else
    {
        sourcePane = leftMatches ? Pane::Left : Pane::Right;
    }

    return sourcePane;
}

std::optional<std::filesystem::path> FolderWindow::GetOtherPaneDestinationForResolvedPaths(std::wstring_view sourcePluginId,
                                                                                           std::wstring_view sourceInstanceContext,
                                                                                           const std::vector<std::filesystem::path>& sourcePaths) const noexcept
{
    const std::optional<Pane> sourcePane = ResolveSourcePaneForResolvedPaths(sourcePluginId, sourceInstanceContext, sourcePaths);
    if (! sourcePane.has_value())
    {
        return std::nullopt;
    }

    const Pane destinationPane        = OppositePane(sourcePane.value());
    const PaneState& destinationState = destinationPane == Pane::Left ? _leftPane : _rightPane;
    return destinationState.folderView.GetFolderPath();
}

HRESULT FolderWindow::ExecuteViewerAction(const HostViewerActionRequest& request, uint64_t* taskId) noexcept
{
    if (taskId)
        *taskId = 0u;
    wil::com_ptr_nothrow<IUnknown> sourceIdentity;
    if (! request.fileSystem || FAILED(request.fileSystem->QueryInterface(IID_PPV_ARGS(sourceIdentity.put()))))
        return E_INVALIDARG;
    const auto matches = [&](const PaneState& pane) noexcept
    {
        wil::com_ptr_nothrow<IUnknown> identity;
        return pane.fileSystem && SUCCEEDED(pane.fileSystem->QueryInterface(IID_PPV_ARGS(identity.put()))) && identity.get() == sourceIdentity.get();
    };
    if (matches(_leftPane) && matches(_rightPane) && (_leftPane.pluginId != _rightPane.pluginId || _leftPane.instanceContext != _rightPane.instanceContext))
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    Pane sourcePane = GetActivePane();
    if (! matches(sourcePane == Pane::Left ? _leftPane : _rightPane))
    {
        sourcePane = OppositePane(sourcePane);
        if (! matches(sourcePane == Pane::Left ? _leftPane : _rightPane))
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }
    PaneState& source = sourcePane == Pane::Left ? _leftPane : _rightPane;
    // Copy bindings before any navigation or confirmation can pump messages and change panes.
    const std::wstring pluginId = source.pluginId;
    const std::wstring shortId  = source.pluginShortId;
    const std::wstring context  = source.instanceContext;
    if (request.action == HOST_VIEWER_OPEN_OTHER_PANE || request.action == HOST_VIEWER_OPEN_FOCUS_PANE)
        return ExecuteInPaneLocation(request.action == HOST_VIEWER_OPEN_OTHER_PANE ? OppositePane(GetActivePane()) : GetActivePane(),
                                     pluginId,
                                     shortId,
                                     context,
                                     std::filesystem::path(request.paths[0]),
                                     request.focusItemDisplayName ? std::wstring_view(request.focusItemDisplayName) : std::wstring_view{},
                                     0u,
                                     true);
    std::vector<std::filesystem::path> paths;
    paths.reserve(request.pathCount);
    for (uint32_t index = 0u; index < request.pathCount; ++index)
        paths.emplace_back(request.paths[index]);
    return StartFileOperationForResolvedPaths(
        pluginId,
        context,
        FILESYSTEM_DELETE,
        std::move(paths),
        static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE |
                                     (request.action == HOST_VIEWER_RECYCLE ? FILESYSTEM_FLAG_USE_RECYCLE_BIN : FILESYSTEM_FLAG_NONE)),
        true,
        taskId);
}

HRESULT FolderWindow::StartFileOperationForResolvedPaths(std::wstring_view sourcePluginId,
                                                         std::wstring_view sourceInstanceContext,
                                                         FileSystemOperation operation,
                                                         std::vector<std::filesystem::path> sourcePaths,
                                                         FileSystemFlags flags,
                                                         bool requireConfirmation,
                                                         uint64_t* taskIdOut) noexcept
{
    if (taskIdOut)
    {
        *taskIdOut = 0;
    }

    if (sourcePluginId.empty())
    {
        return E_INVALIDARG;
    }

    if (sourcePaths.empty())
    {
        return S_FALSE;
    }
    if (RefuseResolvedFileOperationForPendingExit(sourcePluginId, sourceInstanceContext, sourcePaths, operation))
    {
        return kFileOperationRefusedForPendingExit;
    }

    EnsureFileOperations();
    if (! _fileOperations)
    {
        return E_FAIL;
    }

    const std::optional<Pane> resolvedSourcePane = ResolveSourcePaneForResolvedPaths(sourcePluginId, sourceInstanceContext, sourcePaths);
    if (! resolvedSourcePane.has_value())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const Pane sourcePane  = resolvedSourcePane.value();
    PaneState& sourceState = sourcePane == Pane::Left ? _leftPane : _rightPane;
    if (! sourceState.fileSystem)
    {
        return E_POINTER;
    }

    if (! CanSameFileSystemOperation(sourceState.fileSystem, sourcePaths.front().native(), operation, sourceState.pluginId, flags))
    {
        Debug::Error(L"FolderWindow::StartFileOperationForResolvedPaths provider rejected operation plugin:{} op:{}.",
                     sourceState.pluginId,
                     static_cast<unsigned int>(operation));
        sourceState.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation,
                                                FolderView::OverlaySeverity::Error,
                                                LoadStringResource(nullptr, IDS_CAPTION_ERROR),
                                                LoadStringResource(nullptr, IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS));
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const bool waitForOthers = _fileOperations->ShouldQueueNewTask();
    const FileOperationPromptDispatchScope promptDispatch(*this);
    return _fileOperations->AdmitOperation(operation,
                                           sourcePane,
                                           std::nullopt,
                                           sourceState.fileSystem,
                                           std::move(sourcePaths),
                                           {},
                                           flags,
                                           waitForOthers,
                                           0,
                                           std::nullopt,
                                           requireConfirmation || WantsOperationConfirmation(_settings, operation),
                                           nullptr,
                                           taskIdOut,
                                           {},
                                           {},
                                           {},
                                           {},
                                           std::nullopt,
                                           FileOperations::DeleteOrigin::FindResults);
}

HRESULT FolderWindow::StartFileOperationForResolvedItemsToOtherPane(std::wstring_view sourcePluginId,
                                                                    std::wstring_view sourceInstanceContext,
                                                                    FileSystemOperation operation,
                                                                    std::vector<ResolvedFileOperationItem> items,
                                                                    std::optional<std::filesystem::path>* outDestinationFolder,
                                                                    uint64_t* taskIdOut,
                                                                    std::wstring confirmationMessage) noexcept
{
    if (taskIdOut)
    {
        *taskIdOut = 0;
    }

    if (outDestinationFolder)
    {
        outDestinationFolder->reset();
    }

    if (sourcePluginId.empty() || (operation != FILESYSTEM_COPY && operation != FILESYSTEM_MOVE))
    {
        return E_INVALIDARG;
    }

    if (items.empty())
    {
        return S_FALSE;
    }

    std::vector<std::filesystem::path> sourcePaths;
    sourcePaths.reserve(items.size());
    for (const ResolvedFileOperationItem& item : items)
    {
        if (item.sourcePath.empty() || item.destinationPath.empty())
        {
            return E_INVALIDARG;
        }
        sourcePaths.push_back(item.sourcePath);
    }
    if (RefuseResolvedFileOperationForPendingExit(sourcePluginId, sourceInstanceContext, sourcePaths, operation))
    {
        return kFileOperationRefusedForPendingExit;
    }

    EnsureFileOperations();
    if (! _fileOperations)
    {
        return E_FAIL;
    }

    const std::optional<Pane> resolvedSourcePane = ResolveSourcePaneForResolvedPaths(sourcePluginId, sourceInstanceContext, sourcePaths);
    if (! resolvedSourcePane.has_value())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const Pane sourcePane = resolvedSourcePane.value();
    const Pane destPane   = OppositePane(sourcePane);
    PaneState& src        = sourcePane == Pane::Left ? _leftPane : _rightPane;
    PaneState& dest       = destPane == Pane::Left ? _leftPane : _rightPane;
    if (! src.fileSystem || ! dest.fileSystem)
    {
        return E_POINTER;
    }

    if (! SanityCheckBothPanes(src, dest, operation))
    {
        return E_FAIL;
    }

    const std::optional<std::filesystem::path> destinationFolder = dest.folderView.GetFolderPath();
    if (! destinationFolder.has_value())
    {
        return E_FAIL;
    }
    if (outDestinationFolder)
    {
        *outDestinationFolder = destinationFolder.value();
    }

    const bool waitForOthers                                = _fileOperations->ShouldQueueNewTask();
    const bool contextSame                                  = CompareStringOrdinal(src.pluginId.c_str(), -1, dest.pluginId.c_str(), -1, TRUE) == CSTR_EQUAL &&
                                                              NavigationLocation::EqualsNoCase(src.instanceContext, dest.instanceContext);
    wil::com_ptr_nothrow<IFileSystem> destinationFileSystem = contextSame ? nullptr : dest.fileSystem;
    if (! destinationFileSystem && ! CanSameFileSystemOperation(src.fileSystem, sourcePaths.front().native(), operation, src.pluginId))
    {
        Debug::Error(L"FolderWindow::StartFileOperationForResolvedItemsToOtherPane provider rejected same-filesystem operation plugin:{} op:{}.",
                     src.pluginId,
                     static_cast<unsigned int>(operation));
        src.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation,
                                        FolderView::OverlaySeverity::Error,
                                        LoadStringResource(nullptr, IDS_CAPTION_ERROR),
                                        LoadStringResource(nullptr, IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS));
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const bool requireConfirmation = operation == FILESYSTEM_MOVE;
    const FileOperationPromptDispatchScope promptDispatch(*this);
    return _fileOperations->AdmitOperation(operation,
                                           sourcePane,
                                           destPane,
                                           src.fileSystem,
                                           std::move(sourcePaths),
                                           destinationFolder.value(),
                                           FILESYSTEM_FLAG_NONE,
                                           waitForOthers,
                                           0,
                                           FileOperationState::ExecutionMode::PerItem,
                                           requireConfirmation,
                                           std::move(destinationFileSystem),
                                           taskIdOut,
                                           std::move(items),
                                           std::move(confirmationMessage));
}

HRESULT FolderWindow::StartFileOperationForResolvedPathsToOtherPane(std::wstring_view sourcePluginId,
                                                                    std::wstring_view sourceInstanceContext,
                                                                    FileSystemOperation operation,
                                                                    std::vector<std::filesystem::path> sourcePaths,
                                                                    FileSystemFlags flags,
                                                                    std::optional<std::filesystem::path>* outDestinationFolder,
                                                                    uint64_t* taskIdOut) noexcept
{
    if (taskIdOut)
    {
        *taskIdOut = 0;
    }

    if (outDestinationFolder)
    {
        outDestinationFolder->reset();
    }

    if (sourcePluginId.empty() || (operation != FILESYSTEM_COPY && operation != FILESYSTEM_MOVE))
    {
        return E_INVALIDARG;
    }

    if (sourcePaths.empty())
    {
        return S_FALSE;
    }
    if (RefuseResolvedFileOperationForPendingExit(sourcePluginId, sourceInstanceContext, sourcePaths, operation))
    {
        return kFileOperationRefusedForPendingExit;
    }

    EnsureFileOperations();
    if (! _fileOperations)
    {
        return E_FAIL;
    }

    const std::optional<Pane> resolvedSourcePane = ResolveSourcePaneForResolvedPaths(sourcePluginId, sourceInstanceContext, sourcePaths);
    if (! resolvedSourcePane.has_value())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const Pane sourcePane = resolvedSourcePane.value();
    const Pane destPane   = OppositePane(sourcePane);
    PaneState& src        = sourcePane == Pane::Left ? _leftPane : _rightPane;
    PaneState& dest       = destPane == Pane::Left ? _leftPane : _rightPane;
    if (! src.fileSystem || ! dest.fileSystem)
    {
        return E_POINTER;
    }

    if (! SanityCheckBothPanes(src, dest, operation))
    {
        return E_FAIL;
    }

    const std::optional<std::filesystem::path> destinationFolder = dest.folderView.GetFolderPath();
    if (! destinationFolder.has_value())
    {
        return E_FAIL;
    }
    if (outDestinationFolder)
    {
        *outDestinationFolder = destinationFolder.value();
    }

    const bool waitForOthers                                = _fileOperations->ShouldQueueNewTask();
    const bool contextSame                                  = CompareStringOrdinal(src.pluginId.c_str(), -1, dest.pluginId.c_str(), -1, TRUE) == CSTR_EQUAL &&
                                                              NavigationLocation::EqualsNoCase(src.instanceContext, dest.instanceContext);
    wil::com_ptr_nothrow<IFileSystem> destinationFileSystem = contextSame ? nullptr : dest.fileSystem;
    if (! destinationFileSystem && ! CanSameFileSystemOperation(src.fileSystem, sourcePaths.front().native(), operation, src.pluginId, flags))
    {
        Debug::Error(L"FolderWindow::StartFileOperationForResolvedPathsToOtherPane provider rejected same-filesystem operation plugin:{} op:{}.",
                     src.pluginId,
                     static_cast<unsigned int>(operation));
        src.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation,
                                        FolderView::OverlaySeverity::Error,
                                        LoadStringResource(nullptr, IDS_CAPTION_ERROR),
                                        LoadStringResource(nullptr, IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS));
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }
    const FileOperationPromptDispatchScope promptDispatch(*this);
    return _fileOperations->AdmitOperation(operation,
                                           sourcePane,
                                           destPane,
                                           src.fileSystem,
                                           std::move(sourcePaths),
                                           destinationFolder.value(),
                                           flags,
                                           waitForOthers,
                                           0,
                                           FileOperationState::ExecutionMode::PerItem,
                                           WantsOperationConfirmation(_settings, operation),
                                           std::move(destinationFileSystem),
                                           taskIdOut);
}

HRESULT FolderWindow::StartFileOperationForResolvedPathsToDestination(std::wstring_view sourcePluginId,
                                                                      std::wstring_view sourceInstanceContext,
                                                                      FileSystemOperation operation,
                                                                      std::vector<std::filesystem::path> sourcePaths,
                                                                      std::filesystem::path destinationFolder,
                                                                      FileSystemFlags flags,
                                                                      uint64_t* taskIdOut) noexcept
{
    if (taskIdOut)
    {
        *taskIdOut = 0;
    }

    if (sourcePluginId.empty() || (operation != FILESYSTEM_COPY && operation != FILESYSTEM_MOVE))
    {
        return E_INVALIDARG;
    }

    if (sourcePaths.empty())
    {
        return S_FALSE;
    }

    if (destinationFolder.empty())
    {
        return E_INVALIDARG;
    }
    if (RefuseResolvedFileOperationForPendingExit(sourcePluginId, sourceInstanceContext, sourcePaths, operation))
    {
        return kFileOperationRefusedForPendingExit;
    }

    EnsureFileOperations();
    if (! _fileOperations)
    {
        return E_FAIL;
    }

    const std::optional<Pane> resolvedSourcePane = ResolveSourcePaneForResolvedPaths(sourcePluginId, sourceInstanceContext, sourcePaths);
    if (! resolvedSourcePane.has_value())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const Pane sourcePane = resolvedSourcePane.value();
    PaneState& src        = sourcePane == Pane::Left ? _leftPane : _rightPane;
    if (! src.fileSystem)
    {
        return E_POINTER;
    }

    if (! CanSameFileSystemOperation(src.fileSystem, sourcePaths.front().native(), operation, src.pluginId, flags))
    {
        Debug::Error(L"FolderWindow::StartFileOperationForResolvedPathsToDestination provider rejected same-filesystem operation plugin:{} op:{}.",
                     src.pluginId,
                     static_cast<unsigned int>(operation));
        src.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation,
                                        FolderView::OverlaySeverity::Error,
                                        LoadStringResource(nullptr, IDS_CAPTION_ERROR),
                                        LoadStringResource(nullptr, IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS));
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const bool waitForOthers = _fileOperations->ShouldQueueNewTask();
    const FileOperationPromptDispatchScope promptDispatch(*this);
    return _fileOperations->AdmitOperation(operation,
                                           sourcePane,
                                           std::nullopt,
                                           src.fileSystem,
                                           std::move(sourcePaths),
                                           std::move(destinationFolder),
                                           flags,
                                           waitForOthers,
                                           0,
                                           FileOperationState::ExecutionMode::PerItem,
                                           false,
                                           nullptr,
                                           taskIdOut);
}

void FolderWindow::ShutdownFileOperations() noexcept
{
    // Shutdown can synchronously consume pending completions whose user callback
    // destroys the owner again. Keep the state until the outermost drain returns.
    const FileOperationPromptDispatchScope dispatch(*this);
    _fileOperationsDeferredCloseTarget = nullptr;
    _fileOperationsDeferredClosePosted = false;
    if (_fileOperations)
    {
        _fileOperations->Shutdown();
    }

    // Task storage is already drained. Nested prompts/completions retain only the
    // state object until their dispatch frame unwinds.
    _fileOperationResetDeferred = true;
}

void FolderWindow::ApplyFileOperationsTheme() noexcept
{
    if (_fileOperations)
    {
        _fileOperations->ApplyTheme(_theme);
    }
}

void FolderWindow::CommandToggleFileOperationsIssuesPane()
{
    EnsureFileOperations();
    if (! _fileOperations)
    {
        return;
    }

    _fileOperations->ToggleIssuesPane();
}

void FolderWindow::CommandShowFileOperations()
{
    EnsureFileOperations();
    if (_fileOperations)
    {
        _fileOperations->ShowPopup();
    }
}

bool FolderWindow::IsFileOperationsIssuesPaneVisible() noexcept
{
    if (! _fileOperations)
    {
        return false;
    }

    return _fileOperations->IsIssuesPaneVisible();
}

#ifdef ENABLE_TESTS
FolderWindow::FileOperationState* FolderWindow::DebugGetFileOperationState(bool initializeIfMissing) noexcept
{
    if (initializeIfMissing)
        EnsureFileOperations();
    return _fileOperations.get();
}

bool FolderWindow::DebugWasFileOperationStateRetainedDuringNestedPromptShutdown() const noexcept
{
    return _debugFileOperationStateRetainedDuringNestedPromptShutdown;
}

void FolderWindow::DebugSetFileOperationRequestCallbackEnabled(Pane pane, bool enabled) noexcept
{
    PaneState& state = pane == Pane::Left ? _leftPane : _rightPane;
    if (! enabled)
    {
        state.folderView.SetFileOperationRequestCallback({});
        return;
    }

    state.folderView.SetFileOperationRequestCallback([this, pane](FolderView::FileOperationRequest request) noexcept -> HRESULT
    { return FolderViewFileOperationRequestResult(StartFileOperationFromFolderView(pane, std::move(request))); });
}
#endif

bool FolderWindow::HasActiveFileOperationsForClose() noexcept
{
    if (_fileOperations && _fileOperations->HasActiveOperations())
    {
        return true;
    }
    return std::ranges::any_of(_exitLinkedFolderWindows, [](FolderWindow* linked) noexcept {
        return linked && linked->_fileOperations && linked->_fileOperations->HasActiveOperations();
    });
}

bool FolderWindow::HasCancelableFileOperationsForClose() noexcept
{
    if (_fileOperations && _fileOperations->HasCancelableOperations())
    {
        return true;
    }
    return std::ranges::any_of(_exitLinkedFolderWindows, [](FolderWindow* linked) noexcept {
        return linked && linked->_fileOperations && linked->_fileOperations->HasCancelableOperations();
    });
}

void FolderWindow::ShowFileOperationsPopupForClose() noexcept
{
    if (_fileOperations && _fileOperations->HasActiveOperations())
    {
        _fileOperations->ShowPopup();
        return;
    }
    for (FolderWindow* linked : _exitLinkedFolderWindows)
    {
        if (linked && linked->_fileOperations && linked->_fileOperations->HasActiveOperations())
        {
            linked->_fileOperations->ShowPopup();
            return;
        }
    }
}

bool FolderWindow::IsSecondaryFileOperationsWindow() const noexcept
{
    return _applicationExitFolderWindow != nullptr && _applicationExitFolderWindow != this;
}

bool FolderWindow::ConfirmCancelAllFileOperations(HWND ownerWindow) noexcept
{
    if (! HasActiveFileOperationsForClose())
    {
        // This is also where the resumed close's WM_CLOSE ends the pending exit.
        _fileOperationsDeferredCloseTarget = nullptr;
        _fileOperationsDeferredClosePosted = false;
        return true;
    }

    // The caller's own window is the one to close again once the drain is quiet; the prompt owner
    // below may fall back to this folder window.
    const HWND closeTarget = ownerWindow;
    if (IsFileOperationsExitPending())
    {
        // The exit was already accepted: show the draining tasks instead of asking again, and keep it.
        ShowFileOperationsPopupForClose();
        return false;
    }
    if (! HasCancelableFileOperationsForClose())
    {
        // Every task is already Stopping, so there is nothing left to consent to canceling.
        return CancelAllFileOperationsThenClose(closeTarget);
    }
    if (! ownerWindow)
    {
        ownerWindow = _hWnd.get();
    }

    // A secondary window (Compare Directories) closes only itself and cancels only its own work.
    const bool windowOnly      = IsSecondaryFileOperationsWindow();
    const std::wstring title   = LoadStringResource(nullptr, windowOnly ? IDS_CAPTION_FILEOPS_CLOSE_WINDOW : IDS_CAPTION_FILEOPS_EXIT);
    const std::wstring message = LoadStringResource(nullptr, windowOnly ? IDS_MSG_FILEOPS_CANCEL_ALL_CLOSE_WINDOW : IDS_MSG_FILEOPS_CANCEL_ALL_EXIT);

    HostPromptRequest prompt{};
    prompt.sizeBytes     = sizeof(prompt);
    prompt.scope         = HOST_ALERT_SCOPE_WINDOW;
    prompt.severity      = HOST_ALERT_INFO;
    prompt.buttons       = HOST_PROMPT_BUTTONS_OK_CANCEL;
    prompt.targetWindow  = ownerWindow;
    prompt.title         = title.c_str();
    prompt.message       = message.c_str();
    prompt.defaultResult = HOST_PROMPT_RESULT_CANCEL;

    const FileOperationPromptDispatchScope promptDispatch(*this);
    HostPromptResult promptResult = HOST_PROMPT_RESULT_NONE;
    const HRESULT hrPrompt        = HostShowPrompt(prompt, nullptr, &promptResult);
    if (FAILED(hrPrompt) || promptResult != HOST_PROMPT_RESULT_OK)
    {
        return false;
    }

    return CancelAllFileOperationsThenClose(closeTarget);
}

bool FolderWindow::CancelAllFileOperationsThenClose(HWND closeTarget) noexcept
{
    if (! HasActiveFileOperationsForClose())
    {
        _fileOperationsDeferredCloseTarget = nullptr;
        _fileOperationsDeferredClosePosted = false;
        return true;
    }
    // C1: cancellation drains off the UI thread. The window stays alive, its popup shows every
    // task Stopping, and the close resumes from the completion path once the last task has been
    // reaped there; the WM_DESTROY join then finds nothing to wait for. The application exit also
    // cancels every linked secondary engine through its normal cancel path; each one going quiet
    // resumes this close too.
    if (_fileOperations)
    {
        _fileOperations->CancelAll();
    }
    for (FolderWindow* linked : _exitLinkedFolderWindows)
    {
        if (linked && linked->_fileOperations)
        {
            linked->_fileOperations->CancelAll();
        }
    }
    _fileOperationsDeferredCloseTarget = closeTarget != nullptr ? closeTarget : GetAncestor(_hWnd.get(), GA_ROOT);
    _fileOperationsDeferredClosePosted = false;
    return false;
}

bool FolderWindow::IsFileOperationsExitPending() const noexcept
{
    return _fileOperationsDeferredCloseTarget != nullptr ||
           (_applicationExitFolderWindow != nullptr && _applicationExitFolderWindow != this && _applicationExitFolderWindow->IsFileOperationsExitPending());
}

void FolderWindow::SetApplicationExitFolderWindow(FolderWindow* applicationFolderWindow) noexcept
{
    if (applicationFolderWindow == this)
    {
        applicationFolderWindow = nullptr;
    }
    FolderWindow* const previous = std::exchange(_applicationExitFolderWindow, applicationFolderWindow);
    if (previous == applicationFolderWindow)
    {
        return;
    }
    if (previous)
    {
        std::erase(previous->_exitLinkedFolderWindows, this);
        // This engine no longer holds back an accepted application exit.
        previous->ResumeDeferredCloseIfFileOperationsQuiet();
    }
    if (applicationFolderWindow)
    {
        applicationFolderWindow->_exitLinkedFolderWindows.push_back(this);
    }
}

bool FolderWindow::RefuseFileOperationForPendingExit(Pane pane, FileSystemOperation operation) noexcept
{
    if (! IsFileOperationsExitPending())
    {
        return false;
    }
    ShowFileOperationRefusedForPendingExit(pane, operation);
    return true;
}

bool FolderWindow::RefuseFileOperationForPendingExit(Pane pane, UINT operationLabelId) noexcept
{
    if (! IsFileOperationsExitPending())
        return false;
    Debug::Warning(L"FolderWindow: a new archive command was refused because {} is pending (label={}).", FileOperationsExitPendingReason(), operationLabelId);
    ShowFileOperationRefusedForPendingExit(pane, operationLabelId);
    return true;
}

bool FolderWindow::RefuseResolvedFileOperationForPendingExit(std::wstring_view sourcePluginId,
                                                             std::wstring_view sourceInstanceContext,
                                                             const std::vector<std::filesystem::path>& sourcePaths,
                                                             FileSystemOperation operation) noexcept
{
    if (! IsFileOperationsExitPending())
    {
        return false;
    }
    const Pane pane = ResolveSourcePaneForResolvedPaths(sourcePluginId, sourceInstanceContext, sourcePaths).value_or(GetFocusedPane());
    ShowFileOperationRefusedForPendingExit(pane, operation);
    return true;
}

std::wstring_view FolderWindow::FileOperationsExitPendingReason() const noexcept
{
    // A secondary window refusing for its own accepted close says that window is closing, not the application.
    const bool windowClosing = IsSecondaryFileOperationsWindow() && ! _applicationExitFolderWindow->IsFileOperationsExitPending();
    return windowClosing ? L"this window's accepted close" : L"the application exit";
}

void FolderWindow::ShowFileOperationRefusedForPendingExit(Pane pane, FileSystemOperation operation) noexcept
{
    Debug::Warning(L"FolderWindow: a new file operation was refused because {} is pending (op={}).",
                   FileOperationsExitPendingReason(),
                   static_cast<unsigned int>(operation));
    const UINT operationId = operation == FILESYSTEM_COPY               ? static_cast<UINT>(IDS_FILEOP_OPERATION_COPY)
                             : operation == FILESYSTEM_MOVE             ? static_cast<UINT>(IDS_FILEOP_OPERATION_MOVE)
                             : operation == FILESYSTEM_RENAME           ? static_cast<UINT>(IDS_FILEOP_OPERATION_RENAME)
                             : operation == FILESYSTEM_CREATE_DIRECTORY ? static_cast<UINT>(IDS_CAPTION_CREATE_DIR)
                                                                        : static_cast<UINT>(IDS_FILEOP_OPERATION_DELETE);
    ShowFileOperationRefusedForPendingExit(pane, operationId);
}

void FolderWindow::ShowFileOperationRefusedForPendingExit(Pane pane, UINT operationLabelId) noexcept
{
    // Use the window-specific wording for a secondary window acknowledging its own close.
    const bool windowClosing = IsSecondaryFileOperationsWindow() && ! _applicationExitFolderWindow->IsFileOperationsExitPending();
    std::wstring title       = LoadStringResource(nullptr, windowClosing ? IDS_CAPTION_FILEOPS_CLOSE_WINDOW : IDS_CAPTION_FILEOPS_EXIT);
    std::wstring message     = FormatStringResource(nullptr,
                                                    windowClosing ? IDS_FMT_PANE_FILEOP_REFUSED_CLOSE_PENDING : IDS_FMT_PANE_FILEOP_REFUSED_EXIT_PENDING,
                                                    LoadStringResource(nullptr, operationLabelId));
    ShowPaneAlertOverlay(pane,
                         FolderView::ErrorOverlayKind::Operation,
                         FolderView::OverlaySeverity::Warning,
                         std::move(title),
                         std::move(message),
                         kFileOperationRefusedForPendingExit);
}

void FolderWindow::ResumeDeferredCloseIfFileOperationsQuiet() noexcept
{
    if (IsSecondaryFileOperationsWindow())
    {
        // This engine going quiet can be the last one an accepted application exit waits for.
        _applicationExitFolderWindow->ResumeDeferredCloseIfFileOperationsQuiet();
    }
    if (_fileOperationsDeferredCloseTarget == nullptr || _fileOperationsDeferredClosePosted || HasActiveFileOperationsForClose())
    {
        return;
    }
    // The exit stays pending, still refusing new work, until the posted WM_CLOSE is handled: a
    // message queued ahead of it (a Change Case result, a posted Delete command) must not start work
    // that this close would then ask to cancel again. The close handler ends it
    // (ConfirmCancelAllFileOperations finds nothing active); the settle message posted right behind
    // the WM_CLOSE ends it when the target closed another way or stayed open, so a later close or
    // operation is never blocked.
    const HWND closeTarget = _fileOperationsDeferredCloseTarget;
    if (IsWindow(closeTarget) == FALSE || PostMessageW(closeTarget, WM_CLOSE, 0, 0) == FALSE)
    {
        _fileOperationsDeferredCloseTarget = nullptr;
        Debug::Warning(L"FolderWindow: the deferred application close could not resume after file operations went quiet.");
        return;
    }
    _fileOperationsDeferredClosePosted = true;
    if (! _hWnd || PostMessageW(_hWnd.get(), WndMsg::kFileOperationsDeferredCloseSettled, 0, 0) == FALSE)
    {
        // Nothing would end the pending exit if the close were not handled; end it now instead.
        _fileOperationsDeferredCloseTarget = nullptr;
        _fileOperationsDeferredClosePosted = false;
    }
}

void FolderWindow::OnFileOperationsDeferredCloseSettled() noexcept
{
    // Posted behind the resumed WM_CLOSE on this thread, so that close has been handled. A close
    // deferred again since then has its own WM_CLOSE still to come.
    if (! _fileOperationsDeferredClosePosted)
    {
        return;
    }
    _fileOperationsDeferredCloseTarget = nullptr;
    _fileOperationsDeferredClosePosted = false;
}

void FolderWindow::CommandDelete(Pane pane)
{
    SetActivePane(pane);
    PaneState& state = pane == Pane::Left ? _leftPane : _rightPane;
    if (! _fileOperations)
    {
        state.folderView.CommandDelete();
        return;
    }

    if (! state.fileSystem)
    {
        return;
    }

    std::vector<std::filesystem::path> paths = state.folderView.GetSelectedOrFocusedPaths();
    if (paths.empty())
    {
        return;
    }

    const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_USE_RECYCLE_BIN);

    if (! CanSameFileSystemOperation(state.fileSystem, paths.front().native(), FILESYSTEM_DELETE, state.pluginId, flags))
    {
        Debug::Error(L"FolderWindow::CommandDelete provider rejected delete plugin:{}.", state.pluginId);
        state.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation,
                                          FolderView::OverlaySeverity::Error,
                                          LoadStringResource(nullptr, IDS_CAPTION_ERROR),
                                          LoadStringResource(nullptr, IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS));
        return;
    }

    // Homogeneous Local Recycle can group sibling paths into one Shell batch.
    // Admission chooses per-item execution if any items require permanent consent.
    const bool waitForOthers                                        = _fileOperations->ShouldQueueNewTask();
    const std::optional<FileSystemPathIdentity> removalPathIdentity = TryGetStablePathIdentity(state.fileSystem.get(), paths.front().native(), state.pluginId);
    const uint64_t removalFocusToken = removalPathIdentity.has_value() ? state.folderView.BeginRemovalFocusTracking(paths, removalPathIdentity.value()) : 0u;
    uint64_t taskId                  = 0u;
    const FileOperationPromptDispatchScope promptDispatch(*this);
    const HRESULT startHr = _fileOperations->AdmitOperation(FILESYSTEM_DELETE,
                                                            pane,
                                                            std::nullopt,
                                                            state.fileSystem,
                                                            std::move(paths),
                                                            {},
                                                            flags,
                                                            waitForOthers,
                                                            0,
                                                            std::nullopt,
                                                            WantsOperationConfirmation(_settings, FILESYSTEM_DELETE),
                                                            nullptr,
                                                            &taskId);
    if (SUCCEEDED(startHr) && taskId != 0u && removalFocusToken != 0u)
    {
        _fileOperationRequestCompletionCallbacks.insert_or_assign(taskId,
                                                                  [this, pane, removalFocusToken](const FileOperationCompletedEvent& event)
        {
            PaneState& sourceState                                         = pane == Pane::Left ? _leftPane : _rightPane;
            const std::vector<FolderView::RemovalDisposition> dispositions = BuildDenseRemovedSourceDispositions(event);
            sourceState.folderView.CompleteRemovalFocusTracking(removalFocusToken, dispositions);
        });
    }
    else
    {
        state.folderView.CompleteRemovalFocusTracking(removalFocusToken, std::span<const FolderView::RemovalDisposition>{});
    }
    ReportFileOperationAdmissionFailure(pane, FILESYSTEM_DELETE, startHr);
}

void FolderWindow::CommandPermanentDelete(Pane pane)
{
    SetActivePane(pane);
    EnsureFileOperations();

    PaneState& state = pane == Pane::Left ? _leftPane : _rightPane;
    if (! _fileOperations || ! state.fileSystem)
    {
        return;
    }

    std::vector<std::filesystem::path> paths = state.folderView.GetSelectedOrFocusedPaths();
    if (paths.empty())
    {
        return;
    }

    const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);

    if (! CanSameFileSystemOperation(state.fileSystem, paths.front().native(), FILESYSTEM_DELETE, state.pluginId, flags))
    {
        Debug::Error(L"FolderWindow::CommandPermanentDelete provider rejected delete plugin:{}.", state.pluginId);
        state.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation,
                                          FolderView::OverlaySeverity::Error,
                                          LoadStringResource(nullptr, IDS_CAPTION_ERROR),
                                          LoadStringResource(nullptr, IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS));
        return;
    }

    const bool waitForOthers                                        = _fileOperations->ShouldQueueNewTask();
    const std::optional<FileSystemPathIdentity> removalPathIdentity = TryGetStablePathIdentity(state.fileSystem.get(), paths.front().native(), state.pluginId);
    const uint64_t removalFocusToken = removalPathIdentity.has_value() ? state.folderView.BeginRemovalFocusTracking(paths, removalPathIdentity.value()) : 0u;
    uint64_t taskId                  = 0u;
    const FileOperationPromptDispatchScope promptDispatch(*this);
    const HRESULT startHr = _fileOperations->AdmitOperation(FILESYSTEM_DELETE,
                                                            pane,
                                                            std::nullopt,
                                                            state.fileSystem,
                                                            std::move(paths),
                                                            {},
                                                            flags,
                                                            waitForOthers,
                                                            0,
                                                            FileOperationState::ExecutionMode::PerItem,
                                                            true,
                                                            nullptr,
                                                            &taskId);
    if (SUCCEEDED(startHr) && taskId != 0u && removalFocusToken != 0u)
    {
        _fileOperationRequestCompletionCallbacks.insert_or_assign(taskId,
                                                                  [this, pane, removalFocusToken](const FileOperationCompletedEvent& event)
        {
            PaneState& sourceState                                         = pane == Pane::Left ? _leftPane : _rightPane;
            const std::vector<FolderView::RemovalDisposition> dispositions = BuildDenseRemovedSourceDispositions(event);
            sourceState.folderView.CompleteRemovalFocusTracking(removalFocusToken, dispositions);
        });
    }
    else
    {
        state.folderView.CompleteRemovalFocusTracking(removalFocusToken, std::span<const FolderView::RemovalDisposition>{});
    }
    ReportFileOperationAdmissionFailure(pane, FILESYSTEM_DELETE, startHr);
}

void FolderWindow::ReportFileOperationAdmissionFailure(Pane pane, FileSystemOperation operation, HRESULT hr)
{
    if (SUCCEEDED(hr) || hr == HRESULT_FROM_WIN32(ERROR_CANCELLED) || hr == HRESULT_FROM_WIN32(ERROR_SHUTDOWN_IN_PROGRESS) ||
        hr == kFileOperationRefusedAlreadyReported)
    {
        return;
    }
    if (hr == kFileOperationRefusedForPendingExit)
    {
        ShowFileOperationRefusedForPendingExit(pane, operation);
        return;
    }

    Debug::Error(
        L"FolderWindow: a pane file operation was not started (op={}, hr=0x{:08X}).", static_cast<unsigned int>(operation), static_cast<unsigned long>(hr));
    const UINT titleId   = operation == FILESYSTEM_COPY   ? static_cast<UINT>(IDS_FILEOP_OPERATION_COPY)
                           : operation == FILESYSTEM_MOVE ? static_cast<UINT>(IDS_FILEOP_OPERATION_MOVE)
                                                          : static_cast<UINT>(IDS_FILEOP_OPERATION_DELETE);
    std::wstring title   = LoadStringResource(nullptr, titleId);
    std::wstring message = FormatStringResource(nullptr, IDS_FMT_PANE_FILEOP_NOT_STARTED, static_cast<unsigned long>(hr));
    ShowPaneAlertOverlay(pane, FolderView::ErrorOverlayKind::Operation, FolderView::OverlaySeverity::Error, std::move(title), std::move(message), hr);
}

bool FolderWindow::SanityCheckBothPanes(FolderWindow::PaneState& src, FolderWindow::PaneState& dest, FileSystemOperation operation)
{
    bool ok                                                      = true;
    bool sameFolder                                              = false;
    bool contextsDiffer                                          = false;
    bool destinationUnsettled                                    = false;
    const std::optional<std::filesystem::path> sourceFolder      = src.folderView.GetFolderPath();
    const std::optional<std::filesystem::path> destinationFolder = dest.folderView.GetFolderPath();
    if (! _fileOperations)
    {
        Debug::Error(L"FolderWindow::SanityCheckBothPanes No active file operations.");
        ok = false;
    }

    if (ok && (! src.fileSystem || ! dest.fileSystem))
    {
        Debug::Error(L"FolderWindow::SanityCheckBothPanes Source or destination pane has no file system.");
        ok = false;
    }

    if (ok && (src.pluginId.empty() || dest.pluginId.empty()))
    {
        Debug::Error(L"FolderWindow::SanityCheckBothPanes Source or destination pane has no file system metadata.");
        ok = false;
    }

    if (ok && (! sourceFolder.has_value() || ! destinationFolder.has_value()))
    {
        Debug::Error(L"FolderWindow::SanityCheckBothPanes No source or destination path.");
        ok = false;
    }

    if (ok && ! dest.folderView.IsCurrentFolderEnumerated())
    {
        Debug::Warning(L"FolderWindow::SanityCheckBothPanes rejected an operation while the destination folder is still loading.");
        destinationUnsettled = true;
        ok                   = false;
    }

    if (ok)
    {
        const bool contextSame = CompareStringOrdinal(src.pluginId.c_str(), -1, dest.pluginId.c_str(), -1, TRUE) == CSTR_EQUAL &&
                                 NavigationLocation::EqualsNoCase(src.instanceContext, dest.instanceContext);
        contextsDiffer         = ! contextSame;

        if (operation == FILESYSTEM_MOVE && contextSame && sourceFolder.has_value() && destinationFolder.has_value() &&
            NavigationLocation::EqualsNoCase(sourceFolder->native(), destinationFolder->native()))
        {
            Debug::Error(L"FolderWindow::SanityCheckBothPanes Move source and destination folder are the same: {}.", sourceFolder->native());
            sameFolder = true;
            ok         = false;
        }
    }

    if (ok && contextsDiffer && (operation == FILESYSTEM_COPY || operation == FILESYSTEM_MOVE))
    {
        if (! CanCrossFileSystemCopyMove(
                src.fileSystem.get(), sourceFolder->native(), src.pluginId, dest.fileSystem.get(), destinationFolder->native(), dest.pluginId, operation))
        {
            Debug::Error(L"FolderWindow::SanityCheckBothPanes Cross-filesystem operation not allowed src:{} dest:{} op:{}.",
                         src.pluginId,
                         dest.pluginId,
                         static_cast<unsigned int>(operation));
            ok = false;
        }
    }
    else if (ok && ! contextsDiffer && ! CanSameFileSystemOperation(src.fileSystem, sourceFolder->native(), operation, src.pluginId))
    {
        Debug::Error(L"FolderWindow::SanityCheckBothPanes provider rejected same-filesystem operation plugin:{} op:{}.",
                     src.pluginId,
                     static_cast<unsigned int>(operation));
        contextsDiffer = true;
        ok             = false;
    }

    if (! ok && _hWnd)
    {
        const std::wstring title   = LoadStringResource(nullptr, IDS_CAPTION_ERROR);
        int messageId              = destinationUnsettled ? IDS_MSG_PANE_OP_DESTINATION_LOADING
                                     : sameFolder         ? IDS_MSG_PANE_OP_REQUIRES_DIFFERENT_FOLDER
                                     : contextsDiffer     ? IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS
                                                          : IDS_MSG_PANE_OP_REQUIRES_SAME_FS;
        const std::wstring message = LoadStringResource(nullptr, static_cast<UINT>(messageId));
        src.folderView.ShowAlertOverlay(FolderView::ErrorOverlayKind::Operation, FolderView::OverlaySeverity::Error, title, message);
        return false;
    }

    return ok;
}

void FolderWindow::CommandCopyToOtherPane(Pane sourcePane, bool withOptions)
{
    SetActivePane(sourcePane);
    const Pane destPane = sourcePane == Pane::Left ? Pane::Right : Pane::Left;

    PaneState& src  = sourcePane == Pane::Left ? _leftPane : _rightPane;
    PaneState& dest = destPane == Pane::Left ? _leftPane : _rightPane;

    if (! SanityCheckBothPanes(src, dest, FILESYSTEM_COPY))
    {
        return;
    }

    std::vector<std::filesystem::path> paths = src.folderView.GetSelectedOrFocusedPaths();
    if (paths.empty())
    {
        auto srcPath = src.currentPath.has_value() ? src.currentPath.value().c_str() : L"(unknown)";
        Debug::Error(L"FolderWindow::CommandCopyToOtherPane No selected paths: {}", srcPath);
        return;
    }

    // Preview covers the target path. Show it before even an instant rename can complete.
    const bool showOptions =
        withOptions || WantsOperationConfirmation(_settings, FILESYSTEM_COPY) || (dest.previewTabSelected && IsPreviewPaneOpenForSource(sourcePane));
    const FileOperationPromptDispatchScope promptDispatch(*this);
    const HRESULT startHr =
        _fileOperations->AdmitPaneTransfer(FILESYSTEM_COPY, sourcePane, std::move(paths), dest.folderView.GetFolderPath().value(), showOptions);
    ReportFileOperationAdmissionFailure(sourcePane, FILESYSTEM_COPY, startHr);
}

void FolderWindow::CommandMoveToOtherPane(Pane sourcePane, bool withOptions)
{
    SetActivePane(sourcePane);
    const Pane destPane = sourcePane == Pane::Left ? Pane::Right : Pane::Left;

    PaneState& src  = sourcePane == Pane::Left ? _leftPane : _rightPane;
    PaneState& dest = destPane == Pane::Left ? _leftPane : _rightPane;

    if (! SanityCheckBothPanes(src, dest, FILESYSTEM_MOVE))
    {
        return;
    }

    std::vector<std::filesystem::path> paths = src.folderView.GetSelectedOrFocusedPaths();
    if (paths.empty())
    {
        auto srcPath = src.currentPath.has_value() ? src.currentPath.value().c_str() : L"(unknown)";
        Debug::Error(L"FolderWindow::CommandMoveToOtherPane No selected paths: {}", srcPath);
        return;
    }

    // Preview covers the target path. Show it before even an instant rename can complete.
    const bool showOptions =
        withOptions || WantsOperationConfirmation(_settings, FILESYSTEM_MOVE) || (dest.previewTabSelected && IsPreviewPaneOpenForSource(sourcePane));
    const std::optional<FileSystemPathIdentity> removalPathIdentity = TryGetStablePathIdentity(src.fileSystem.get(), paths.front().native(), src.pluginId);
    const uint64_t removalFocusToken = removalPathIdentity.has_value() ? src.folderView.BeginRemovalFocusTracking(paths, removalPathIdentity.value()) : 0u;
    uint64_t taskId                  = 0u;
    const FileOperationPromptDispatchScope promptDispatch(*this);
    const HRESULT startHr =
        _fileOperations->AdmitPaneTransfer(FILESYSTEM_MOVE, sourcePane, std::move(paths), dest.folderView.GetFolderPath().value(), showOptions, &taskId);
    if (SUCCEEDED(startHr) && taskId != 0u && removalFocusToken != 0u)
    {
        _fileOperationRequestCompletionCallbacks.insert_or_assign(taskId,
                                                                  [this, sourcePane, removalFocusToken](const FileOperationCompletedEvent& event)
        {
            PaneState& sourceState                                         = sourcePane == Pane::Left ? _leftPane : _rightPane;
            const std::vector<FolderView::RemovalDisposition> dispositions = BuildDenseRemovedSourceDispositions(event);
            sourceState.folderView.CompleteRemovalFocusTracking(removalFocusToken, dispositions);
        });
    }
    else
    {
        src.folderView.CompleteRemovalFocusTracking(removalFocusToken, std::span<const FolderView::RemovalDisposition>{});
    }
    ReportFileOperationAdmissionFailure(sourcePane, FILESYSTEM_MOVE, startHr);
}

LRESULT FolderWindow::OnFileOperationCompleted(WPARAM wp, LPARAM lp) noexcept
{
    const FileOperationPromptDispatchScope dispatch(*this);
    auto posted = TakeMessagePayload<FileOperationState::TaskCompletedPayload>(_hWnd.get(), WndMsg::kFileOperationCompleted, lp);
    FileOperationState::TaskCompletedPayload payload{};
    if (posted)
    {
        payload = *posted;
    }
    else if (lp != 0 || ! _fileOperations || ! _fileOperations->TakeFallbackCompletedPayload(static_cast<uint64_t>(wp), payload))
    {
        // x-lifetime#7: an early payload-less wake means a fallback completion waits for its worker
        // join; return the backed-off recovery heartbeat to its fast cadence until it is adopted.
        if (lp == 0 && _fileOperations && _hWnd && _fileOperations->HasPendingFallbackCompletions())
            static_cast<void>(SetTimer(_hWnd.get(), kFileOperationPresentationTimerId, FileOperationState::kCompletionRecoveryHeartbeatMs, nullptr));
        return 0;
    }

    ApplyFileOperationCompletion(payload.taskId, payload.hr, payload.warningCount, payload.errorCount, payload.partialOutcome);
    ResumeDeferredCloseIfFileOperationsQuiet();
    return 0;
}

LRESULT FolderWindow::OnFileOperationBatchRenameArtifactPrompt(const WPARAM wp, const LPARAM lp) noexcept
{
    const uint64_t taskId = static_cast<uint64_t>(wp);
    auto payload = TakeMessagePayload<FileOperationState::BatchRenameArtifactPromptPayload>(_hWnd.get(), WndMsg::kFileOperationBatchRenameArtifactPrompt, lp);
    if (! _fileOperations)
    {
        return 0;
    }

    if (! payload)
    {
        // A consumed/drained token is stale; only the documented zero-lParam fallback
        // may wake a task without a correlated request identity.
        if (lp != 0)
        {
            return 0;
        }
        _fileOperations->CompleteBatchRenameArtifactPromptByTaskId(taskId, HRESULT_FROM_WIN32(ERROR_SHUTDOWN_IN_PROGRESS));
        return 0;
    }

    const FileOperationPromptDispatchScope promptDispatch(*this);
    _fileOperations->OnBatchRenameArtifactPrompt(std::move(payload));
    return 0;
}

LRESULT FolderWindow::OnFileOperationClipboardMoveReady(const WPARAM wp, const LPARAM lp) noexcept
{
    const uint64_t taskId = static_cast<uint64_t>(wp);
    auto payload          = TakeMessagePayload<FileOperationState::ClipboardMoveReadyPayload>(_hWnd.get(), WndMsg::kFileOperationClipboardMoveReady, lp);
    if (! _fileOperations)
    {
        return 0;
    }

    if (! payload)
    {
        if (lp != 0)
            return 0; // Stale nonzero tokens cannot cancel a newer admission by task ID.
        _fileOperations->CompleteClipboardMoveAdmissionByTaskId(taskId, HRESULT_FROM_WIN32(ERROR_SHUTDOWN_IN_PROGRESS));
        return 0;
    }

    // Clipboard/OLE can dispatch nested window messages. Retain FileOperationState during the
    // callback; the state method itself re-finds the task after the callback returns.
    const FileOperationPromptDispatchScope promptDispatch(*this);
    _fileOperations->OnClipboardMoveReady(std::move(payload));
    return 0;
}

void FolderWindow::OnFileOperationPresentationChanged() noexcept
{
    const FileOperationPromptDispatchScope dispatch(*this);
    if (! _fileOperations)
    {
        KillTimer(_hWnd.get(), kFileOperationPresentationTimerId);
        return;
    }

    _fileOperations->RecoverFallbackCompletions();
    if (! _hWnd)
        return;
    ResumeDeferredCloseIfFileOperationsQuiet();
    // I35 R8: the decision mirror before the popup refresh (a mirror that takes the focus announces the
    // prompt first), the pending-decision indicator after it (the flash needs the revealed popup). A run of
    // decisions that just emptied asks for one more look once it settled.
    _fileOperations->ReconcileDecisionMirror();
    std::optional<UINT> nextDelay = _fileOperations->RefreshDeferredTaskPresentation();
    if (const std::optional<UINT> settle = _fileOperations->UpdateDecisionPendingIndicator(); settle.has_value())
        nextDelay = nextDelay.has_value() ? (std::min)(nextDelay.value(), settle.value()) : settle;
    if (! nextDelay.has_value())
    {
        KillTimer(_hWnd.get(), kFileOperationPresentationTimerId);
        return;
    }

    if (SetTimer(_hWnd.get(), kFileOperationPresentationTimerId, (std::max)(1u, nextDelay.value()), nullptr) == 0)
    {
        _fileOperations->RevealPendingTasksImmediately();
    }
}

void FolderWindow::ApplyFileOperationCompletion(uint64_t taskId, HRESULT hr, unsigned long warningCount, unsigned long errorCount, bool partialOutcome) noexcept
{
    if (! _fileOperations)
    {
        return;
    }

#ifdef ENABLE_TESTS
    _fileOperations->DebugRecordCompletionApplyTidForSelfTest(GetCurrentThreadId());
    if (FileOperationsSelfTest::IsRunning())
    {
        FileOperationsSelfTest::NotifyTaskCompleted(this, taskId, hr);
    }
#endif

    FileOperationState::Task* task = _fileOperations->FindTask(taskId);
    if (! task)
    {
        if (auto completionIt = _fileOperationRequestCompletionCallbacks.find(taskId); completionIt != _fileOperationRequestCompletionCallbacks.end())
        {
            FileOperationCompletedCallback completion = std::move(completionIt->second);
            _fileOperationRequestCompletionCallbacks.erase(completionIt);
            if (completion)
            {
                FileOperationCompletedEvent missingTaskEvent{};
                missingTaskEvent.taskId = taskId;
                missingTaskEvent.hr     = hr;
                completion(missingTaskEvent);
            }
        }
        return;
    }

    const auto selectedAdmission              = task->LoadSelectedAdmission();
    const Pane sourcePane                     = task->GetSourcePane();
    const std::optional<Pane> destinationPane = selectedAdmission->destination->pane;
    const bool hasResolvedItems               = selectedAdmission->destination->resolvedItems.size() == task->_sourcePaths.size();
    const std::shared_ptr<const FileOperations::FileOperationPlanGroup> plans = selectedAdmission->plans;

    const auto pathIdentityForIndex = [&](size_t index, bool destination) noexcept -> const FileSystemPathIdentity*
    {
        if (! plans)
        {
            return nullptr;
        }

        for (const FileOperations::FileOperationPlan& plan : *plans)
        {
            if (const auto* transfer = std::get_if<FileOperations::TransferPlan>(&plan))
            {
                if (index < transfer->selectedItems.size())
                {
                    const auto& identity = destination ? transfer->destinationEndpoint.pathIdentity : transfer->sourceEndpoint.pathIdentity;
                    return identity ? &*identity : nullptr;
                }
                index -= transfer->selectedItems.size();
                continue;
            }
            if (const auto* rename = std::get_if<FileOperations::RenamePlan>(&plan))
            {
                if (index < rename->finalMappings.size())
                    return rename->endpoint.pathIdentity ? &*rename->endpoint.pathIdentity : nullptr;
                index -= rename->finalMappings.size();
                continue;
            }
            if (const auto* deletePlan = std::get_if<FileOperations::DeletePlan>(&plan))
            {
                if (index < deletePlan->selectedItems.size())
                    return ! destination && deletePlan->endpoint.pathIdentity ? &*deletePlan->endpoint.pathIdentity : nullptr;
                index -= deletePlan->selectedItems.size();
            }
        }
        return nullptr;
    };

    const auto resolvedProviderParentForIndex =
        [&](size_t index, const std::filesystem::path& path, bool destination) noexcept -> std::optional<std::filesystem::path>
    {
        const auto* identity = pathIdentityForIndex(index, destination);
        if (! identity)
        {
            return std::nullopt;
        }

        std::wstring providerParentPath;
        if (! TryGetFileSystemParentPath(*identity, path.native(), providerParentPath))
        {
            return std::nullopt;
        }
        return std::filesystem::path(std::move(providerParentPath));
    };

    const auto resolvedDestinationForIndex = [&](size_t index) noexcept -> std::optional<std::filesystem::path>
    {
        if ((task->GetOperation() == FILESYSTEM_COPY || task->GetOperation() == FILESYSTEM_MOVE) && plans)
        {
            size_t currentIndex = 0u;
            for (const FileOperations::FileOperationPlan& plan : *plans)
            {
                const auto* transfer = std::get_if<FileOperations::TransferPlan>(&plan);
                if (transfer == nullptr)
                {
                    return std::nullopt;
                }
                if (index < currentIndex + transfer->selectedItems.size())
                {
                    std::wstring destination;
                    if (! FileOperations::TryResolveTransferDestinationProviderPath(*transfer, index - currentIndex, destination))
                    {
                        return std::nullopt;
                    }
                    if (hasResolvedItems && (! transfer->destinationEndpoint.pathIdentity.has_value() ||
                                             ! EquivalentPath(transfer->destinationEndpoint.pathIdentity.value(),
                                                              destination,
                                                              selectedAdmission->destination->resolvedItems[index].destinationPath.native())))
                    {
                        return std::nullopt;
                    }
                    return std::filesystem::path(std::move(destination));
                }
                currentIndex += transfer->selectedItems.size();
            }
            return std::nullopt;
        }

        if (task->GetOperation() == FILESYSTEM_RENAME && plans)
        {
            size_t currentIndex = 0u;
            for (const FileOperations::FileOperationPlan& plan : *plans)
            {
                const auto* rename = std::get_if<FileOperations::RenamePlan>(&plan);
                if (rename == nullptr)
                {
                    return std::nullopt;
                }
                if (index < currentIndex + rename->finalMappings.size())
                {
                    const auto& step = rename->finalMappings[index - currentIndex];
                    return step.providerJoinedPath.empty() ? std::nullopt : std::optional<std::filesystem::path>(step.providerJoinedPath);
                }
                currentIndex += rename->finalMappings.size();
            }
        }

        return std::nullopt;
    };

    const auto isResolvedDirectoryShell = [&](size_t index) noexcept -> bool
    { return hasResolvedItems && selectedAdmission->destination->resolvedItems[index].kind == ResolvedFileOperationItemKind::DirectoryShell; };

    FileOperationCompletedEvent e{};
    e.taskId          = taskId;
    e.operation       = task->GetOperation();
    e.sourcePane      = sourcePane;
    e.destinationPane = destinationPane;
    e.sourcePaths     = task->_sourcePaths;
    {
        std::scoped_lock lock(task->_sourceItemStatusMutex);
        e.itemOutcomes.reserve(task->_sourceItemResultBuilders.size());
        for (const FileOperationState::Task::SourceItemResultBuilder& builder : task->_sourceItemResultBuilders)
        {
            if (builder.terminal.has_value())
            {
                const FileOperations::FileOperationItemResult& result = builder.terminal.value();
                e.itemOutcomes.push_back(FileOperationItemOutcome{
                    .sourceIndex           = result.sourceIndex,
                    .publication           = result.publication,
                    .verification          = result.verification,
                    .sourceDisposition     = result.sourceDisposition,
                    .completion            = result.completion,
                    .ownedStageDisposition = result.ownedStageDisposition,
                    .status                = result.status,
                    .finalSourcePath       = std::filesystem::path(result.finalSourcePath),
                    .finalDestinationPath  = std::filesystem::path(result.finalDestinationPath),
                });
            }
        }
    }
    e.destinationFolder = selectedAdmission->destination->folder;
    if ((destinationPane.has_value() && (task->GetOperation() == FILESYSTEM_COPY || task->GetOperation() == FILESYSTEM_MOVE)) ||
        task->GetOperation() == FILESYSTEM_RENAME)
    {
        e.destinationPaths.reserve(task->_sourcePaths.size());
        for (size_t index = 0; index < task->_sourcePaths.size(); ++index)
        {
            if (const auto destination = resolvedDestinationForIndex(index); destination.has_value())
            {
                e.destinationPaths.push_back(destination.value());
            }
        }
    }
    e.hr = hr;

    if (auto completionIt = _fileOperationRequestCompletionCallbacks.find(taskId); completionIt != _fileOperationRequestCompletionCallbacks.end())
    {
        FileOperationCompletedCallback completion = std::move(completionIt->second);
        _fileOperationRequestCompletionCallbacks.erase(completionIt);
        if (completion)
        {
            completion(e);
            if (! _hWnd || ! _fileOperations || _fileOperations->FindTask(taskId) != task)
                return;
        }
    }

    if (! _fileOperationCompletedCallbacks.empty())
    {
        // Iterate over a copy: a callback may unsubscribe (or subscribe) while handling the event.
        const auto subscriptions = _fileOperationCompletedCallbacks;
        for (const FileOperationCompletedSubscription& subscription : subscriptions)
        {
            if (subscription.hasLifetimeGuard && subscription.lifetimeGuard.expired())
            {
                continue;
            }
            if (subscription.callback)
            {
                subscription.callback(e);
                if (! _hWnd || ! _fileOperations || _fileOperations->FindTask(taskId) != task)
                    return;
            }
        }
    }

    PaneState& src            = sourcePane == Pane::Left ? _leftPane : _rightPane;
    DirectoryInfoCache& cache = DirectoryInfoCache::GetInstance();

    std::vector<const FileOperationItemOutcome*> outcomesByIndex(e.operation == FILESYSTEM_CREATE_DIRECTORY ? 1u : task->_sourcePaths.size());
    for (const FileOperationItemOutcome& outcome : e.itemOutcomes)
    {
        if (outcome.sourceIndex < outcomesByIndex.size())
            outcomesByIndex[outcome.sourceIndex] = &outcome;
    }
    const auto outcomeForIndex = [&](size_t index) noexcept -> const FileOperationItemOutcome*
    { return index < outcomesByIndex.size() ? outcomesByIndex[index] : nullptr; };

    const auto sameRoute =
        [](std::wstring_view leftPlugin, std::wstring_view leftInstance, std::wstring_view rightPlugin, std::wstring_view rightInstance) noexcept
    { return NavigationLocation::EqualsNoCase(leftPlugin, rightPlugin) && NavigationLocation::EqualsNoCase(leftInstance, rightInstance); };

    const DirectoryInfoCache::ContextKey sourceCacheContext =
        DirectoryInfoCache::MakeContextKey(task->_sourcePluginId, task->_sourcePluginShortId, task->_sourceInstanceContext);
    const DirectoryInfoCache::ContextKey destinationCacheContext = DirectoryInfoCache::MakeContextKey(
        selectedAdmission->destination->pluginId, selectedAdmission->destination->pluginShortId, selectedAdmission->destination->instanceContext);

    bool refreshLeft                  = false;
    bool refreshRight                 = false;
    const auto scheduleVisibleRefresh = [&](bool sourceRoute, const FileSystemPathIdentity* identity, const std::filesystem::path& parent) noexcept
    {
        if (parent.empty())
            return;
        const auto paneMatches = [&](const PaneState& paneState) noexcept
        {
            const auto& pluginId = sourceRoute ? task->_sourcePluginId : selectedAdmission->destination->pluginId;
            const auto& instance = sourceRoute ? task->_sourceInstanceContext : selectedAdmission->destination->instanceContext;
            if (! paneState.fileSystem || ! sameRoute(paneState.pluginId, paneState.instanceContext, pluginId, instance))
                return false;
            const auto currentFolder = paneState.folderView.GetFolderPath();
            return currentFolder &&
                   (identity ? EquivalentPath(*identity, currentFolder->native(), parent.native()) : currentFolder->native() == parent.native());
        };
        refreshLeft  = refreshLeft || paneMatches(_leftPane);
        refreshRight = refreshRight || paneMatches(_rightPane);
    };

    const auto forceRefreshPane = [&](PaneState& paneState)
    {
        const auto folder = paneState.folderView.GetFolderPath();
        if (! paneState.fileSystem || ! folder.has_value() || ! cache.IsFolderWatched(paneState.fileSystem.get(), folder.value()))
        {
            paneState.folderView.ForceRefresh();
        }
    };

    {
        PaneState* dst = destinationPane.has_value() ? &(destinationPane.value() == Pane::Left ? _leftPane : _rightPane) : nullptr;

        switch (e.operation)
        {
            case FILESYSTEM_COPY:
            case FILESYSTEM_MOVE:
            case FILESYSTEM_DELETE:
            case FILESYSTEM_RENAME:
            {
                const bool rename       = e.operation == FILESYSTEM_RENAME;
                const auto& targetRoute = rename ? sourceCacheContext : destinationCacheContext;
                const bool sameContext  = rename || sameRoute(task->_sourcePluginId,
                                                              task->_sourceInstanceContext,
                                                              selectedAdmission->destination->pluginId,
                                                              selectedAdmission->destination->instanceContext);
                std::unordered_set<std::filesystem::path> sourceParents;
                std::unordered_set<std::filesystem::path> destinationParents;
                for (size_t index = 0; index < task->_sourcePaths.size(); ++index)
                {
                    const auto* outcome                  = outcomeForIndex(index);
                    const bool skipped                   = outcome && outcome->completion == FileOperations::ItemCompletion::Skipped;
                    const bool sourceRemoved             = outcome && outcome->sourceDisposition == FileOperations::SourceDisposition::Removed;
                    const bool published                 = outcome && outcome->publication == FileOperations::PublicationState::Published;
                    const bool destinationMayHaveChanged = ! outcome || published ||
                                                           outcome->ownedStageDisposition == FileOperations::OwnedStageDisposition::RetainedIncomplete ||
                                                           (! skipped && outcome->publication == FileOperations::PublicationState::Unknown);

                    std::optional<std::filesystem::path> destination;
                    if (e.operation != FILESYSTEM_DELETE && destinationMayHaveChanged)
                    {
                        if (outcome && ! outcome->finalDestinationPath.empty())
                            destination = outcome->finalDestinationPath;
                        else
                            destination = resolvedDestinationForIndex(index);

                        auto parent = destination ? resolvedProviderParentForIndex(index, *destination, true) : std::nullopt;
                        if (! parent && ! rename && ! selectedAdmission->destination->folder.empty())
                            parent = selectedAdmission->destination->folder;
                        if (parent && ! parent->empty() && destinationParents.insert(*parent).second)
                        {
                            cache.NotifyFolderContentsChanged(targetRoute, *parent);
                            scheduleVisibleRefresh(rename, pathIdentityForIndex(index, true), *parent);
                        }
                    }

                    if (e.operation == FILESYSTEM_COPY || (skipped && ! sourceRemoved && ! published))
                        continue;
                    const auto& source             = task->_sourcePaths[index];
                    const bool notifySourceRemoval = sourceRemoved && ! isResolvedDirectoryShell(index);
                    if (notifySourceRemoval)
                    {
                        if (sameContext && published && destination)
                            cache.NotifyPathMoved(sourceCacheContext, source, *destination);
                        else
                            cache.NotifyPathDeleted(sourceCacheContext, source);
                    }

                    const auto parent = resolvedProviderParentForIndex(index, source, false);
                    if (parent && ! parent->empty() && sourceParents.insert(*parent).second)
                    {
                        if (! notifySourceRemoval)
                            cache.NotifyFolderContentsChanged(sourceCacheContext, *parent);
                        scheduleVisibleRefresh(true, pathIdentityForIndex(index, false), *parent);
                    }
                }
                break;
            }
            case FILESYSTEM_CREATE_DIRECTORY:
            {
                if (! plans || plans->size() != 1u)
                    break;
                const auto* create  = std::get_if<FileOperations::CreateDirectoryAdmission>(&plans->front());
                const auto* outcome = outcomeForIndex(0u);
                if (! create || ! outcome || ! create->endpoint.pathIdentity ||
                    (outcome->publication != FileOperations::PublicationState::Published && outcome->publication != FileOperations::PublicationState::Unknown))
                    break;

                const auto& parent   = create->providerParentPath;
                const auto& identity = create->endpoint.pathIdentity.value();
                const bool created   = outcome->publication == FileOperations::PublicationState::Published && ! task->_createdDirectory.empty();
                cache.NotifyFolderContentsChanged(sourceCacheContext, parent);
                std::wstring createdLeaf;
                if (created)
                    static_cast<void>(TryGetFileSystemLeafName(identity, task->_createdDirectory.native(), createdLeaf));

                const auto refresh = [&](PaneState& paneState)
                {
                    const auto currentFolder = paneState.folderView.GetFolderPath();
                    if (! paneState.fileSystem || ! currentFolder || ! NavigationLocation::EqualsNoCase(paneState.pluginId, task->_sourcePluginId) ||
                        ! NavigationLocation::EqualsNoCase(paneState.instanceContext, task->_sourceInstanceContext) ||
                        ! EquivalentPath(identity, currentFolder->native(), parent.native()))
                        return;

                    if (&paneState == &src)
                    {
                        if (! createdLeaf.empty())
                            paneState.folderView.RememberFocusedItemForFolder(parent, createdLeaf);
                        paneState.folderView.ForceRefresh();
                    }
                    else if (! cache.IsFolderWatched(paneState.fileSystem.get(), parent))
                        paneState.folderView.ForceRefresh();
                };
                refresh(_leftPane);
                refresh(_rightPane);
                break;
            }
            default:
                forceRefreshPane(src);
                if (dst != nullptr)
                {
                    forceRefreshPane(*dst);
                }
                break;
        }
    }
    if (refreshLeft)
        _leftPane.folderView.ForceRefresh();
    if (refreshRight)
        _rightPane.folderView.ForceRefresh();
    const bool autoDismissSuccess = _fileOperations->GetAutoDismissSuccess();
    _fileOperations->RemoveTask(taskId);
    if (autoDismissSuccess && ! partialOutcome && warningCount == 0u && errorCount == 0u)
    {
        _fileOperations->DismissCompletedTask(taskId, true);
    }
}
