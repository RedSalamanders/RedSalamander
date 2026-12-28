// Included by FolderWindow.FileOperations.Tests.Runner.cpp; the reducer matrix is deterministic and
// filesystem-free. Task callback/finalizer and provider witnesses are separated below.

#include <array>
#include <atomic>
#include <initializer_list>
#include <limits>
#include <thread>

[[nodiscard]] bool RunFileOperationLocalAncestryProbeSelfTest(SelfTestState& state) noexcept
{
    const auto root = state.tempRoot / L"local-ancestry-probe";
    if (! RecreateEmptyDirectory(root / L"real" / L"tree" / L"inner") || ! RecreateEmptyDirectory(root / L"outside" / L"inner"))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    if (! TryCreateJunction(root / L"alias", root / L"real"))
        return false;
    const auto identity = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem();
    const auto source   = root / L"alias" / L"tree";
    const auto probe    = [&](const std::filesystem::path& destination, bool cancel = false) noexcept
    { return FileOperations::ProbeLocalDirectoryTransferAncestry(source.native(), destination.native(), identity, [cancel]() noexcept { return cancel; }); };
    const auto inside = [](const FileOperations::LocalDirectoryAncestryProbeResult& observation) noexcept
    { return observation.destinationInsideSource && observation.status == HRESULT_FROM_WIN32(ERROR_INVALID_NAME); };
    const auto outside = [](const FileOperations::LocalDirectoryAncestryProbeResult& observation) noexcept
    { return ! observation.destinationInsideSource && observation.status == S_OK; };
    const auto unanswered = [](const FileOperations::LocalDirectoryAncestryProbeResult& observation, HRESULT expectedStatus) noexcept
    { return ! observation.destinationInsideSource && observation.status == expectedStatus; };
    bool passed = inside(probe(root / L"real" / L"tree" / L"inner" / L"tree")) && inside(probe(root / L"real" / L"tree")) &&
                  inside(probe(root / L"real" / L"tree" / L"missing-parent" / L"tree")) && outside(probe(root / L"outside" / L"inner" / L"tree")) &&
                  unanswered(probe(root / L"outside" / L"inner" / L"tree", true), HRESULT_FROM_WIN32(ERROR_CANCELLED));
    // The source's interior link points outward. A non-follow transfer cannot reach that
    // marker by traversal and must not be rejected as a recursive self-copy.
    if (! TryCreateJunction(root / L"real" / L"tree" / L"outside", root / L"outside"))
        return false;
    passed = passed && outside(probe(root / L"outside" / L"inner" / L"tree"));
    if (! SelfTest::WriteTextFile(root / L"blocked-parent", "fixture"))
        return false;
    passed = passed && unanswered(probe(root / L"blocked-parent" / L"tree"), HRESULT_FROM_WIN32(ERROR_DIRECTORY));
    // Exercise extended input and an ordinary spelling beyond MAX_PATH in the same sandbox.
    auto deep = root / L"real" / L"tree";
    for (unsigned int level = 0u; level < 6u; ++level)
        deep /= L"synthetic-long-directory-component-0123456789";
    std::error_code error;
    std::filesystem::create_directories(std::filesystem::path(Common::Paths::ToExtendedWin32Path(deep.native())), error);
    if (error)
        return false;
    passed = passed && inside(probe(deep / L"missing" / L"tree")) &&
             inside(FileOperations::ProbeLocalDirectoryTransferAncestry(
                 Common::Paths::ToExtendedWin32Path(source.native()), Common::Paths::ToExtendedWin32Path((deep / L"tree").native()), identity, []() noexcept {
        return false;
    }));
    const auto fenceParent = root / L"control-fence";
    if (! RecreateEmptyDirectory(fenceParent))
        return false;
    bool retirementAttempted = false;
    bool retirementRefused   = false;
    std::filesystem::path fencedControl;
    const auto fenced = FileOperations::ProbeLocalDirectoryTransferAncestry(source.native(),
                                                                            (fenceParent / L"target").native(),
                                                                            identity,
                                                                            [&]() noexcept
    {
        if (! retirementAttempted)
        {
            std::error_code listError;
            std::filesystem::directory_iterator entry(fenceParent, listError);
            const std::filesystem::directory_iterator end;
            for (; ! listError && entry != end; entry.increment(listError))
            {
                if (! entry->path().filename().native().starts_with(L"inside-source-check."))
                    continue;
                fencedControl              = entry->path();
                const std::wstring control = Common::Paths::ToExtendedWin32Path(fencedControl.native());
                const BOOL deleted         = DeleteFileW(control.c_str());
                const DWORD deleteError    = deleted ? ERROR_SUCCESS : GetLastError();
                const std::wstring renamed = control + L".renamed";
                const BOOL moved           = MoveFileW(control.c_str(), renamed.c_str());
                const DWORD moveError      = moved ? ERROR_SUCCESS : GetLastError();
                retirementAttempted        = true;
                retirementRefused          = ! deleted && ! moved && deleteError == ERROR_SHARING_VIOLATION && moveError == ERROR_SHARING_VIOLATION;
                break;
            }
        }
        return false;
    });
    std::error_code fencedExistsError;
    passed = passed && outside(fenced) && retirementAttempted && retirementRefused && ! std::filesystem::exists(fencedControl, fencedExistsError) &&
             ! fencedExistsError;

    const auto movedParent   = root / L"control-parent";
    const auto renamedParent = root / L"control-parent-renamed";
    if (! RecreateEmptyDirectory(movedParent))
        return false;
    bool parentAttempted  = false;
    bool parentMoved      = false;
    DWORD parentMoveError = ERROR_SUCCESS;
    const auto moved      = FileOperations::ProbeLocalDirectoryTransferAncestry(source.native(),
                                                                                (movedParent / L"target").native(),
                                                                                identity,
                                                                                [&]() noexcept
    {
        if (! parentAttempted)
        {
            std::error_code listError;
            std::filesystem::directory_iterator entry(movedParent, listError);
            const std::filesystem::directory_iterator end;
            for (; ! listError && entry != end; entry.increment(listError))
            {
                if (! entry->path().filename().native().starts_with(L"inside-source-check."))
                    continue;
                const std::wstring from = Common::Paths::ToExtendedWin32Path(movedParent.native());
                const std::wstring to   = Common::Paths::ToExtendedWin32Path(renamedParent.native());
                parentMoved             = MoveFileW(from.c_str(), to.c_str()) != FALSE;
                parentMoveError         = parentMoved ? ERROR_SUCCESS : GetLastError();
                parentAttempted         = true;
                break;
            }
        }
        return false;
    });
    passed = passed && parentAttempted &&
             (parentMoved ? unanswered(moved, HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND)) || unanswered(moved, HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND))
                          : outside(moved) && (parentMoveError == ERROR_SHARING_VIOLATION || parentMoveError == ERROR_ACCESS_DENIED));
    const auto missingSource = FileOperations::ProbeLocalDirectoryTransferAncestry(
        (root / L"missing-source").native(), (fenceParent / L"target").native(), identity, []() noexcept { return false; });
    passed = passed && unanswered(missingSource, HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND));
    // Drive the real task preflight too: no provider IDs, different source spelling, and a
    // destination subtree that does not yet exist. Refusal precedes parent creation.
    if (! state.fileOps || ! state.fsLocal)
        return false;
    const auto missingFolder = root / L"real" / L"tree" / L"not-created";
    RedSalamander::TestSupport::ScopedEnvironmentVariable noIdentity(kSelfTestEnvBindIdentityUnsupportedPath, root.native());
    FileOperations::QualifiedEndpoint endpoint{.pluginId                 = L"builtin/file-system",
                                               .instanceId               = L"host/default",
                                               .profileId                = L"local",
                                               .rootId                   = L"fixture-ancestry-volume",
                                               .pathIdentity             = identity,
                                               .verificationHostReadback = true,
                                               .cancellationRouteClass   = FileOperations::CancellationRouteClass::Bounded};
    FileOperations::TransferPlan transfer{};
    transfer.intent                         = FileOperations::TransferIntent::Move;
    transfer.strategy                       = FileOperations::OperationStrategy::Managed;
    transfer.sourceEndpoint                 = endpoint;
    transfer.destinationEndpoint            = endpoint;
    transfer.selectedItems                  = {{.providerPath = source.native()}};
    transfer.destination.providerFolderPath = missingFolder.native();
    using State                             = FolderWindow::FileOperationState;
    State::Task task(*state.fileOps);
    task._operation                = FILESYSTEM_MOVE;
    task._executionMode            = State::ExecutionMode::PerItem;
    task._fileSystem               = state.fsLocal;
    task._sourcePaths              = {source};
    task._sourcePluginId           = endpoint.pluginId;
    task._sourcePluginShortId      = L"file";
    task._sourceInstanceContext    = endpoint.instanceId;
    task._sourcePathAttributesHint = {FILE_ATTRIBUTE_DIRECTORY};
    task.InitializeAdmissionInputs(std::make_shared<const FileOperations::FileOperationPlanGroup>(
                                       FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}}),
                                   {.fileSystem      = state.fsLocal,
                                    .folder          = missingFolder,
                                    .pluginId        = endpoint.pluginId,
                                    .pluginShortId   = L"file",
                                    .instanceContext = endpoint.instanceId});
    task.InitializeSourceItemResultBuilders();
    const auto diagnosticCleanup = wil::scope_exit([&]() noexcept { state.fileOps->DebugRemoveDiagnosticsForTask(task._taskId); });
    const HRESULT prepareHr      = task.PrepareMutationInterlockScopes();
    const HRESULT executeHr      = FAILED(prepareHr) ? prepareHr : task.ExecuteOperation();
    std::error_code missingError;
    passed = passed && executeHr == HRESULT_FROM_WIN32(ERROR_INVALID_NAME) && ! std::filesystem::exists(missingFolder, missingError) && ! missingError;
    wil::com_ptr<IFileSystemIO> io;
    if (! state.fsLocal.try_query_to(io.put()))
        return false;
    {
        const auto realView                   = root / L"cross-view-real";
        const auto aliasView                  = root / L"cross-view-alias";
        const auto viewSource                 = aliasView / L"album";
        const auto existingNested             = realView / L"album" / L"inside" / L"album";
        const auto missingNestedParent        = realView / L"album" / L"not-created";
        const auto distinctParent             = root / L"cross-view-distinct";
        constexpr std::string_view kViewBytes = "bound-cross-view-source";
        if (! RecreateEmptyDirectory(existingNested) || ! RecreateEmptyDirectory(distinctParent) || ! TryCreateJunction(aliasView, realView) ||
            ! WriteFileTextFsIo(io, realView / L"album" / L"track.bin", std::string(kViewBytes)))
            return false;
        RedSalamander::TestSupport::ScopedEnvironmentVariable restoreIdentity(kSelfTestEnvBindIdentityUnsupportedPath, std::nullopt);
        RedSalamander::TestSupport::ScopedEnvironmentVariable namespaceView(L"REDSALAMANDER_FILEOPS_BIND_IDENTITY_NAMESPACE_PATH", aliasView.native());
        auto sourceEndpoint        = endpoint;
        auto destinationEndpoint   = endpoint;
        sourceEndpoint.rootId      = L"fixture-cross-view-source";
        destinationEndpoint.rootId = L"fixture-cross-view-destination";
        auto ready                 = FileOperations::PrepareTransferMutationGuard(state.fsLocal.get(),
                                                                                  state.fsLocal.get(),
                                                                                  sourceEndpoint,
                                                                                  destinationEndpoint,
                                                                                  FileOperations::TransferIntent::Copy,
                                                                                  viewSource.native(),
                                                                                  (realView / L"album").native());
        bool sameViewObject        = true;
        bool sameViewRevision      = false;
        const HRESULT crossCheckHr =
            ready.destination.has_value()
                ? FileOperations::CrossCheckBoundObjectIdentity(ready.source, ready.destination.value().authority, sameViewObject, sameViewRevision)
                : E_UNEXPECTED;
        constexpr FileSystemBindFlags viewBindFlags = static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA);
        auto rebound =
            FileOperations::RevalidateObjectAuthority(state.fsLocal.get(), viewSource.native(), sourceEndpoint.profileId, viewBindFlags, ready.source);
        if (ready.state != FileOperations::TransferSafetyState::Ready || ! ready.source.boundObject || ! ready.destination.has_value() ||
            ! ready.destination.value().authority.boundObject || FAILED(crossCheckHr) || sameViewObject ||
            rebound.state != FileOperations::ObjectRevalidationState::Same)
            return false;
        // Drop this observation's pins before exercising the real task, as a remote view
        // may enforce directory-handle sharing independently of its reported ID namespace.
        ready                  = {};
        rebound                = {};
        const auto runViewTask = [&](const std::filesystem::path& destinationParent) noexcept
        {
            FileOperations::TransferPlan viewPlan{};
            viewPlan.intent                         = FileOperations::TransferIntent::Copy;
            viewPlan.strategy                       = FileOperations::OperationStrategy::Copy;
            viewPlan.sourceEndpoint                 = sourceEndpoint;
            viewPlan.destinationEndpoint            = destinationEndpoint;
            viewPlan.selectedItems                  = {{.providerPath = viewSource.native()}};
            viewPlan.destination.providerFolderPath = destinationParent.native();
            State::Task viewTask(*state.fileOps);
            viewTask._operation                = FILESYSTEM_COPY;
            viewTask._executionMode            = State::ExecutionMode::PerItem;
            viewTask._fileSystem               = state.fsLocal;
            viewTask._sourcePaths              = {viewSource};
            viewTask._sourcePluginId           = sourceEndpoint.pluginId;
            viewTask._sourcePluginShortId      = L"file";
            viewTask._sourceInstanceContext    = sourceEndpoint.instanceId;
            viewTask._sourcePathAttributesHint = {FILE_ATTRIBUTE_DIRECTORY};
            viewTask.InitializeAdmissionInputs(std::make_shared<const FileOperations::FileOperationPlanGroup>(
                                                   FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(viewPlan)}}),
                                               {.fileSystem      = state.fsLocal,
                                                .folder          = destinationParent,
                                                .pluginId        = destinationEndpoint.pluginId,
                                                .pluginShortId   = L"file",
                                                .instanceContext = destinationEndpoint.instanceId});
            viewTask.InitializeSourceItemResultBuilders();
            const HRESULT prepared = viewTask.PrepareMutationInterlockScopes();
            return FAILED(prepared) ? prepared : viewTask.ExecuteOperation();
        };
        const HRESULT nestedHr = runViewTask(missingNestedParent);
        std::error_code nestedExistsError;
        const bool nestedParentExists = std::filesystem::exists(missingNestedParent, nestedExistsError);
        const HRESULT distinctHr      = runViewTask(distinctParent);
        std::string sourceBytes;
        std::string distinctBytes;
        passed = passed && nestedHr == HRESULT_FROM_WIN32(ERROR_INVALID_NAME) && ! nestedParentExists && ! nestedExistsError && distinctHr == S_OK &&
                 ReadFileTextFsIo(io, viewSource / L"track.bin", sourceBytes) && sourceBytes == kViewBytes &&
                 ReadFileTextFsIo(io, distinctParent / L"album" / L"track.bin", distinctBytes) && distinctBytes == kViewBytes;

        // Differing Local roots do not turn negative namespace IDs into destructive
        // distinctness. Exercise the real Managed admission/prompt, never a copied predicate.
        const auto distinctFileParent = distinctParent / L"file-collision";
        if (! RecreateEmptyDirectory(distinctFileParent) || ! WriteFileTextFsIo(io, distinctFileParent / L"track.bin", "existing-destination"))
            return false;
        for (const unsigned int control : {0u, 1u, 2u})
        {
            const bool sameEntry           = control == 0u;
            const bool identitylessCleanup = control == 2u;
            const auto selectedFile        = viewSource / L"track.bin";
            const auto targetParent        = sameEntry ? realView / L"album" : distinctFileParent;
            const auto targetFile          = targetParent / selectedFile.filename();
            RedSalamander::TestSupport::ScopedEnvironmentVariable sourceIdentity(
                kSelfTestEnvBindIdentityUnsupportedPath, identitylessCleanup ? std::optional<std::wstring_view>(selectedFile.native()) : std::nullopt);
            if (sameEntry)
            {
                RedSalamander::TestSupport::ScopedEnvironmentVariable comparableIds(L"REDSALAMANDER_FILEOPS_BIND_IDENTITY_NAMESPACE_PATH", std::nullopt);
                const auto positive = FileOperations::PrepareTransferMutationGuard(state.fsLocal.get(),
                                                                                   state.fsLocal.get(),
                                                                                   sourceEndpoint,
                                                                                   destinationEndpoint,
                                                                                   FileOperations::TransferIntent::Move,
                                                                                   selectedFile.native(),
                                                                                   targetFile.native());
                if (positive.state != FileOperations::TransferSafetyState::SameObject)
                    return false;
            }
            auto fileGuard        = FileOperations::PrepareTransferMutationGuard(state.fsLocal.get(),
                                                                                 state.fsLocal.get(),
                                                                                 sourceEndpoint,
                                                                                 destinationEndpoint,
                                                                                 FileOperations::TransferIntent::Move,
                                                                                 selectedFile.native(),
                                                                                 targetFile.native());
            bool sameFileObject   = true;
            bool sameFileRevision = false;
            const HRESULT fileCheck =
                fileGuard.destination.has_value()
                    ? FileOperations::CrossCheckBoundObjectIdentity(fileGuard.source, fileGuard.destination.value().authority, sameFileObject, sameFileRevision)
                    : E_UNEXPECTED;
            if (identitylessCleanup ? fileGuard.state != FileOperations::TransferSafetyState::Unsupported || fileGuard.source.boundObject
                                    : fileGuard.state != FileOperations::TransferSafetyState::Ready || ! fileGuard.source.boundObject ||
                                          ! fileGuard.destination.has_value() || FAILED(fileCheck) || sameFileObject)
                return false;
            fileGuard = {};

            FileOperations::TransferPlan filePlan{};
            filePlan.intent                         = FileOperations::TransferIntent::Move;
            filePlan.strategy                       = FileOperations::OperationStrategy::Managed;
            filePlan.sourceEndpoint                 = sourceEndpoint;
            filePlan.destinationEndpoint            = destinationEndpoint;
            filePlan.selectedItems                  = {{.providerPath = selectedFile.native()}};
            filePlan.destination.providerFolderPath = targetParent.native();
            State::Task fileTask(*state.fileOps);
            fileTask._operation                = FILESYSTEM_MOVE;
            fileTask._executionMode            = State::ExecutionMode::PerItem;
            fileTask._fileSystem               = state.fsLocal;
            fileTask._sourcePaths              = {selectedFile};
            fileTask._sourcePluginId           = sourceEndpoint.pluginId;
            fileTask._sourcePluginShortId      = L"file";
            fileTask._sourceInstanceContext    = sourceEndpoint.instanceId;
            fileTask._sourcePathAttributesHint = {FILE_ATTRIBUTE_NORMAL};
            fileTask._perItemMaxConcurrency    = 1u;
            fileTask.InitializeAdmissionInputs(std::make_shared<const FileOperations::FileOperationPlanGroup>(
                                                   FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(filePlan)}}),
                                               {.fileSystem      = state.fsLocal,
                                                .folder          = targetParent,
                                                .pluginId        = destinationEndpoint.pluginId,
                                                .pluginShortId   = L"file",
                                                .instanceContext = destinationEndpoint.instanceId});
            fileTask.InitializeSourceItemResultBuilders();
            const auto fileDiagnostics = wil::scope_exit([&]() noexcept { state.fileOps->DebugRemoveDiagnosticsForTask(fileTask._taskId); });
            if (FAILED(fileTask.PrepareMutationInterlockScopes()))
                return false;
            using Action = State::Task::ConflictAction;
            std::atomic<uint32_t> promptCount{0u};
            std::atomic<bool> discardOffered{false};
            std::atomic<bool> ordinaryActions{true};
            HRESULT fileHr           = E_PENDING;
            const auto fileStartedAt = std::chrono::steady_clock::now();
            {
                const std::jthread responder([&](std::stop_token stop) noexcept
                {
                    uint64_t answeredGeneration = 0u;
                    const auto deadline         = std::chrono::steady_clock::now() + SelfTest::Scale(std::chrono::seconds(5));
                    while (! stop.stop_requested() && std::chrono::steady_clock::now() < deadline)
                    {
                        if (const auto prompt = TryGetConflictPromptCopy(&fileTask);
                            prompt.has_value() && prompt->generation != answeredGeneration && ! prompt->metadataLoading && prompt->buttonsPublishable)
                        {
                            const auto end     = prompt->actions.begin() + static_cast<std::ptrdiff_t>(prompt->actionCount);
                            const auto offered = [&](Action action) noexcept { return std::find(prompt->actions.begin(), end, action) != end; };
                            discardOffered.store(offered(Action::DiscardSource), std::memory_order_release);
                            ordinaryActions.store(offered(Action::Overwrite) && offered(Action::KeepBoth) && offered(Action::Skip) && offered(Action::Cancel),
                                                  std::memory_order_release);
                            // Alias controls always Cancel, even on a vulnerable baseline. Only the distinct-file
                            // identityless control replaces bytes, then exercises the actual cleanup helper.
                            if (fileTask.SubmitConflictDecision(prompt->generation, identitylessCleanup ? Action::Overwrite : Action::Cancel, false))
                            {
                                answeredGeneration = prompt->generation;
                                promptCount.fetch_add(1u, std::memory_order_release);
                            }
                        }
                        Sleep(2);
                    }
                    if (! stop.stop_requested())
                        fileTask.RequestCancel();
                });
                fileHr = fileTask.ExecuteOperation();
            }
            const uint64_t fileElapsedUs  = Debug::Perf::ElapsedUs(fileStartedAt);
            bool retainedAfterPublication = true;
            if (identitylessCleanup)
            {
                static_cast<void>(fileTask.FinalizeTypedItemResults(fileHr));
                const std::scoped_lock resultsLock(fileTask._sourceItemStatusMutex);
                retainedAfterPublication = fileTask._sourceItemResultBuilders.size() == 1u && fileTask._sourceItemResultBuilders.front().terminal.has_value();
                if (retainedAfterPublication)
                {
                    const auto& terminal     = fileTask._sourceItemResultBuilders.front().terminal.value();
                    retainedAfterPublication = terminal.publication == FileOperations::PublicationState::Published &&
                                               terminal.sourceDisposition == FileOperations::SourceDisposition::Retained &&
                                               terminal.completion == FileOperations::ItemCompletion::Completed && SUCCEEDED(terminal.status);
                }
            }
            std::string retainedSource;
            std::string retainedDestination;
            const bool filePassed =
                (identitylessCleanup ? SUCCEEDED(fileHr) : fileHr == HRESULT_FROM_WIN32(ERROR_CANCELLED)) && retainedAfterPublication &&
                promptCount.load(std::memory_order_acquire) == 1u && ! discardOffered.load(std::memory_order_acquire) &&
                ordinaryActions.load(std::memory_order_acquire) && fileTask._alreadyThereSourceRemovedCount.load(std::memory_order_acquire) == 0u &&
                ReadFileTextFsIo(io, selectedFile, retainedSource) && retainedSource == kViewBytes && ReadFileTextFsIo(io, targetFile, retainedDestination) &&
                retainedDestination == (sameEntry || identitylessCleanup ? kViewBytes : std::string_view("existing-destination"));
            Debug::Perf::EmitDurationUs(L"FileOps.SelfTest.LocalCrossRootDistinctness",
                                        identitylessCleanup ? L"identityless-replace" : (sameEntry ? L"same-entry" : L"different-entry"),
                                        fileElapsedUs,
                                        promptCount.load(std::memory_order_acquire),
                                        discardOffered.load(std::memory_order_acquire) ? 1u : 0u,
                                        filePassed ? S_OK : E_FAIL);
            passed = filePassed && passed;
        }
    }
    for (const bool unsupported : {true, false})
    {
        for (const FileSystemOperation operation : {FILESYSTEM_COPY, FILESYSTEM_MOVE})
        {
            const auto caseRoot               = root / std::format(L"same-path-{}-{}", unsupported, static_cast<unsigned int>(operation));
            const auto selected               = caseRoot / L"album";
            const auto originalFile           = selected / L"track.bin";
            constexpr std::string_view kBytes = "same-path-folder-must-survive";
            if (! RecreateEmptyDirectory(selected) || ! WriteFileTextFsIo(io, originalFile, std::string(kBytes)))
                return false;
            RedSalamander::TestSupport::ScopedEnvironmentVariable identitySupport(
                kSelfTestEnvBindIdentityUnsupportedPath, unsupported ? std::optional<std::wstring_view>(selected.native()) : std::nullopt);
            FileOperations::TransferPlan samePathPlan{};
            samePathPlan.intent         = operation == FILESYSTEM_COPY ? FileOperations::TransferIntent::Copy : FileOperations::TransferIntent::Move;
            samePathPlan.strategy       = operation == FILESYSTEM_COPY ? FileOperations::OperationStrategy::Copy : FileOperations::OperationStrategy::Managed;
            samePathPlan.sourceEndpoint = endpoint;
            samePathPlan.destinationEndpoint            = endpoint;
            samePathPlan.selectedItems                  = {{.providerPath = selected.native()}};
            samePathPlan.destination.providerFolderPath = caseRoot.native();
            State::Task samePathTask(*state.fileOps);
            samePathTask._operation                = operation;
            samePathTask._executionMode            = State::ExecutionMode::PerItem;
            samePathTask._fileSystem               = state.fsLocal;
            samePathTask._sourcePaths              = {selected};
            samePathTask._sourcePluginId           = endpoint.pluginId;
            samePathTask._sourcePluginShortId      = L"file";
            samePathTask._sourceInstanceContext    = endpoint.instanceId;
            samePathTask._sourcePathAttributesHint = {FILE_ATTRIBUTE_DIRECTORY};
            samePathTask.InitializeAdmissionInputs(std::make_shared<const FileOperations::FileOperationPlanGroup>(
                                                       FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(samePathPlan)}}),
                                                   {.fileSystem      = state.fsLocal,
                                                    .folder          = caseRoot,
                                                    .pluginId        = endpoint.pluginId,
                                                    .pluginShortId   = L"file",
                                                    .instanceContext = endpoint.instanceId});
            samePathTask.InitializeSourceItemResultBuilders();
            const HRESULT samePrepareHr = samePathTask.PrepareMutationInterlockScopes();
            const HRESULT sameExecuteHr = FAILED(samePrepareHr) ? samePrepareHr : samePathTask.ExecuteOperation();
            std::string originalBytes;
            std::string copiedBytes;
            std::wstring sibling;
            const HRESULT siblingHr      = Common::Paths::BuildUniqueSiblingPathCandidate(selected.native(), true, 2u, sibling);
            const HRESULT expectedMoveHr = HRESULT_FROM_WIN32(unsupported ? ERROR_ALREADY_EXISTS : ERROR_INVALID_NAME);
            const bool preserved         = ReadFileTextFsIo(io, originalFile, originalBytes) && originalBytes == kBytes;
            std::error_code siblingExistsError;
            const bool siblingExists = std::filesystem::exists(std::filesystem::path(sibling), siblingExistsError);
            const bool correct       = operation == FILESYSTEM_COPY
                                           ? sameExecuteHr == S_OK && SUCCEEDED(siblingHr) &&
                                                 ReadFileTextFsIo(io, std::filesystem::path(sibling) / L"track.bin", copiedBytes) && copiedBytes == kBytes
                                           : sameExecuteHr == expectedMoveHr && ! siblingExists && ! siblingExistsError;
            if (! preserved || ! correct)
                AppendLog(std::format(L"Same-path folder unsupported={} operation={} prepare=0x{:08X} execute=0x{:08X} preserved={} correct={}",
                                      unsupported,
                                      static_cast<unsigned int>(operation),
                                      static_cast<unsigned long>(samePrepareHr),
                                      static_cast<unsigned long>(sameExecuteHr),
                                      preserved,
                                      correct));
            passed = passed && preserved && correct;
        }
    }
    Debug::Perf::Emit(L"FileOps.SelfTest.LocalAncestryProbe",
                      L"alias;missing-parent;outward-link;long-path;cancel;invalid-control-parent;control-retirement;control-parent-rename;missing-source",
                      0u,
                      21u,
                      0u,
                      passed ? S_OK : E_FAIL);
    return passed;
}

[[nodiscard]] bool RunFileOperationNativeVolumeDistinctnessSelfTest(SelfTestState& state) noexcept
{
    using Task   = FolderWindow::FileOperationState::Task;
    using Action = Task::ConflictAction;
    if (GetEnvVarTrimmed(kAlternateTestRootEnvVar).empty())
    {
        AppendLog(L"Cross-volume Delete source witness unavailable without the configured alternate test root.");
        return true;
    }

    std::wstring unavailable;
    const auto alternate = TryCreateAlternateWritableVolumeSelfTestRoot(state.tempRoot, unavailable);
    if (! alternate.has_value())
    {
        AppendLog(std::format(L"Cross-volume Delete source witness unavailable: {}.", unavailable));
        return true;
    }
    const auto primary                          = state.tempRoot / L"collision-native-volumes";
    bool fixtureRemoved                         = false;
    const auto cleanup                          = wil::scope_exit([&]() noexcept
    {
        if (! fixtureRemoved)
        {
            static_cast<void>(SelfTest::RemoveAll(primary));
            static_cast<void>(SelfTest::RemoveAll(alternate.value()));
            PruneEmptyAlternateVolumeSandboxParents(alternate.value());
        }
    });
    const auto source                           = primary / L"harbor.txt";
    const auto destination                      = alternate.value() / source.filename();
    constexpr std::string_view sourceBytes      = "Source on the first volume.";
    constexpr std::string_view destinationBytes = "Existing document on the second volume.";
    if (! RecreateEmptyDirectory(primary) || ! SelfTest::WriteTextFile(source, sourceBytes) || ! SelfTest::WriteTextFile(destination, destinationBytes))
        return false;

    using Pane              = FolderWindow::Pane;
    using Mode              = FolderWindow::FileOperationState::ExecutionMode;
    uint64_t taskId         = 0u;
    const auto retire       = wil::scope_exit([&]() noexcept
    {
        if (taskId != 0u && CancelOutstandingSelfTestOperations(state.fileOps))
        {
            state.fileOps->DismissCompletedTask(taskId);
            state.fileOps->DebugRemoveDiagnosticsForTask(taskId);
            state.completedTasks.erase(taskId);
        }
    });
    const auto started      = std::chrono::steady_clock::now();
    const HRESULT admission = state.fileOps->AdmitOperation(FILESYSTEM_MOVE,
                                                            Pane::Left,
                                                            Pane::Right,
                                                            state.fsLocal,
                                                            {source},
                                                            alternate.value(),
                                                            FILESYSTEM_FLAG_NONE,
                                                            false,
                                                            0u,
                                                            Mode::PerItem,
                                                            false,
                                                            state.fsLocal,
                                                            &taskId);
    if (admission != S_OK || taskId == 0u)
        return false;
    std::optional<Task::ConflictPromptState> decision;
    const auto pending = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        decision = TryGetConflictPromptCopy(state.fileOps->FindTask(taskId));
        return (decision.has_value() && decision->buttonsPublishable && ! decision->metadataLoading) || state.completedTasks.contains(taskId);
    },
        {.timeout = SelfTest::Scale(std::chrono::seconds(8)), .operationName = L"cross-volume Delete source question"});
    auto* const task   = state.fileOps->FindTask(taskId);
    const bool offered = pending.conditionMet && task && decision.has_value() && PromptHasAction(decision.value(), Action::DiscardSource);
    if (! offered || ! task->SubmitConflictDecision(decision->generation, Action::DiscardSource, false))
    {
        AppendLog(L"Cross-volume Delete source was absent or the answer was not accepted.");
        return false;
    }
    const auto finished = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return state.completedTasks.contains(taskId) && ! state.fileOps->HasActiveOperations();
    }, {.timeout = SelfTest::Scale(std::chrono::seconds(8)), .operationName = L"cross-volume Delete source completion"});
    if (! finished.conditionMet)
        return false;

    const auto& summary = state.completedTasks.at(taskId);
    const auto* item =
        summary.sourceItemResults.size() == 1u && summary.sourceItemResults.front().has_value() ? &summary.sourceItemResults.front().value() : nullptr;
    std::error_code error;
    std::string bytes;
    wil::com_ptr<IFileSystemIO> io;
    const bool bothObserved  = ! std::filesystem::exists(source, error) && ! error && state.fsLocal.try_query_to(io.put()) &&
                               ReadFileTextFsIo(io, destination, bytes) && bytes == destinationBytes;
    const std::wstring purge = PurgeExpectedRecycledTestItems(1u);
    std::vector<FolderWindow::FileOperationState::CompletedTaskSummary> completedCards;
    state.fileOps->CollectCompletedTasks(completedCards);
    const auto card    = std::ranges::find(completedCards, taskId, &FolderWindow::FileOperationState::CompletedTaskSummary::taskId);
    const bool outcome = summary.hr == S_OK && card != completedCards.end() && card->alreadyThereSourceRemovedCount == 1u &&
                         summary.bridgeStageCreateCount == 0u && item && item->strategy == FileOperations::OperationStrategy::Managed &&
                         item->publication == FileOperations::PublicationState::NotPublished &&
                         item->sourceDisposition == FileOperations::SourceDisposition::Removed && item->completion == FileOperations::ItemCompletion::Completed;
    fixtureRemoved     = SelfTest::RemoveAll(primary) && SelfTest::RemoveAll(alternate.value());
    if (fixtureRemoved)
        PruneEmptyAlternateVolumeSandboxParents(alternate.value());
    const bool passed = bothObserved && outcome && purge.empty() && fixtureRemoved;
    Debug::Perf::EmitDurationUs(
        L"FileOps.SelfTest.LocalCrossRootDistinctness", L"distinct-native-devices", Debug::Perf::ElapsedUs(started), 1u, 1u, passed ? S_OK : E_FAIL);
    AppendLog(std::format(
        L"Cross-volume Delete source: bytes and source absence={} typed outcome={} purge={} cleanup={}", bothObserved, outcome, purge, fixtureRemoved));
    return passed;
}

[[nodiscard]] bool RunMatchingNameRuleMixedKindsSelfTest(SelfTestState& state, const std::filesystem::path& root) noexcept
{
    using Task               = FolderWindow::FileOperationState::Task;
    using Action             = Task::ConflictAction;
    using Bucket             = Task::ConflictBucket;
    using Pane               = FolderWindow::Pane;
    using Mode               = FolderWindow::FileOperationState::ExecutionMode;
    const auto incoming      = root / L"incoming";
    const auto outgoing      = root / L"outgoing";
    const auto otherIncoming = root / L"other-incoming";
    const auto first         = incoming / L"matching.bin";
    const auto last          = otherIncoming / first.filename();
    const auto matching      = outgoing / first.filename();
    const auto fileSource    = incoming / L"file-over-folder";
    const auto folderTarget  = outgoing / fileSource.filename();
    const auto folderSource  = incoming / L"folder-over-file";
    const auto fileTarget    = outgoing / folderSource.filename();
    const auto linkSource    = incoming / L"file-over-link";
    const auto linkTarget    = outgoing / linkSource.filename();
    const auto linkReferent  = root / L"link-referent";
    const auto marker        = L"contents.bin";
    if (! RecreateEmptyDirectory(folderSource) || ! RecreateEmptyDirectory(folderTarget) || ! RecreateEmptyDirectory(otherIncoming) ||
        ! RecreateEmptyDirectory(linkReferent) || ! SelfTest::WriteTextFile(first, "one incoming file") ||
        ! SelfTest::WriteTextFile(last, "another incoming file") || ! SelfTest::WriteTextFile(matching, "the existing file") ||
        ! SelfTest::WriteTextFile(fileSource, "incoming regular file") || ! SelfTest::WriteTextFile(folderTarget / marker, "existing directory contents") ||
        ! SelfTest::WriteTextFile(folderSource / marker, "incoming directory contents") || ! SelfTest::WriteTextFile(fileTarget, "existing regular file") ||
        ! SelfTest::WriteTextFile(linkReferent / marker, "junction referent contents"))
        return false;

    std::vector<std::filesystem::path> selected{first, fileSource, folderSource};
    const bool includeLink = TryCreateJunction(linkTarget, linkReferent);
    bool linkRemoved       = false;
    const auto retireLink  = wil::scope_exit([&]() noexcept
    {
        if (includeLink && ! linkRemoved)
            static_cast<void>(RemoveDirectoryW(linkTarget.c_str()));
    });
    if (includeLink)
    {
        if (! SelfTest::WriteTextFile(linkSource, "incoming file for the junction"))
            return false;
        selected.push_back(linkSource);
    }
    else
    {
        AppendLog(L"Mixed-kind Move could not create the optional destination junction.");
    }
    // Sharing the first destination makes the host process these selected roots in order.
    // Its bytes never change, so the last file can also prove the rule survived both mismatches.
    selected.push_back(last);
    uint64_t id             = 0u;
    const auto retire       = wil::scope_exit([&]() noexcept
    {
        if (id != 0u && CancelOutstandingSelfTestOperations(state.fileOps))
        {
            state.fileOps->DismissCompletedTask(id);
            state.fileOps->DebugRemoveDiagnosticsForTask(id);
            state.completedTasks.erase(id);
        }
    });
    const HRESULT admission = state.fileOps->AdmitOperation(
        FILESYSTEM_MOVE, Pane::Left, Pane::Right, state.fsLocal, selected, outgoing, FILESYSTEM_FLAG_NONE, false, 0u, Mode::PerItem, false, state.fsLocal, &id);
    if (admission != S_OK || id == 0u)
        return false;

    const auto absent = [](const std::filesystem::path& path) noexcept
    {
        std::error_code error;
        return ! std::filesystem::exists(path, error) && ! error;
    };
    const auto expectedPrompts = selected.size() - 1u;
    uint64_t generation        = 0u;
    size_t prompts             = 0u;
    bool promptShape           = true;
    const auto done            = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        auto* const task  = state.fileOps->FindTask(id);
        const auto prompt = TryGetConflictPromptCopy(task);
        if (task && prompt && prompt->generation != generation && prompt->buttonsPublishable)
        {
            bool expected = prompts < expectedPrompts && NavigationLocation::EqualsNoCase(prompt->sourcePath, selected[prompts].native()) &&
                            NavigationLocation::EqualsNoCase(prompt->destinationPath, (outgoing / selected[prompts].filename()).native());
            if (prompts == 0u)
                expected = expected && prompt->bucket == Bucket::RegularFileExists && PromptHasAction(*prompt, Action::DiscardSourceMatchingNames);
            else
            {
                const auto expectedBucket = prompts < 3u ? Bucket::TypeMismatch : Bucket::DestinationLink;
                expected                  = expected && absent(first) && prompt->bucket == expectedBucket && PromptHasAction(*prompt, Action::Skip) &&
                                            ! PromptHasAction(*prompt, Action::DiscardSource) && ! PromptHasAction(*prompt, Action::DiscardSourceMatchingNames);
            }
            promptShape       = promptShape && expected;
            const auto answer = ! expected ? Action::Cancel : prompts == 0u ? Action::DiscardSourceMatchingNames : Action::Skip;
            if (task->SubmitConflictDecision(prompt->generation, answer, false))
            {
                generation = prompt->generation;
                ++prompts;
            }
        }
        return state.completedTasks.contains(id) && ! state.fileOps->HasActiveOperations();
    },
        {.timeout = SelfTest::Scale(std::chrono::seconds(15)), .operationName = L"matching-name Move with mixed collision types"});
    if (! done.conditionMet)
        return false;

    wil::com_ptr<IFileSystemIO> io;
    if (! state.fsLocal.try_query_to(io.put()))
        return false;
    const auto holds = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };
    const DWORD linkAttributes = includeLink ? GetFileAttributesW(linkTarget.c_str()) : 0u;
    const bool disk = absent(first) && absent(last) && holds(matching, "the existing file") && holds(fileSource, "incoming regular file") &&
                      holds(folderTarget / marker, "existing directory contents") && holds(folderSource / marker, "incoming directory contents") &&
                      holds(fileTarget, "existing regular file") &&
                      (! includeLink || (linkAttributes != INVALID_FILE_ATTRIBUTES && (linkAttributes & FILE_ATTRIBUTE_REPARSE_POINT) != 0u &&
                                         holds(linkSource, "incoming file for the junction") && holds(linkReferent / marker, "junction referent contents")));
    linkRemoved     = includeLink && RemoveDirectoryW(linkTarget.c_str()) != FALSE;
    std::vector<FolderWindow::FileOperationState::CompletedTaskSummary> cards;
    state.fileOps->CollectCompletedTasks(cards);
    const auto card          = std::ranges::find(cards, id, &FolderWindow::FileOperationState::CompletedTaskSummary::taskId);
    const auto& completion   = state.completedTasks.at(id);
    const bool typed         = completion.hr == S_FALSE && card != cards.end() && card->alreadyThereSourceRemovedCount == 2u &&
                               card->skippedWorkItemCount == selected.size() - 2u && card->failedWorkItemCount == 0u && card->publishedItemCount == 0u &&
                               completion.bridgeStageCreateCount == 0u;
    const std::wstring purge = PurgeExpectedRecycledTestItems(2u);
    const bool passed        = promptShape && prompts == expectedPrompts && disk && (! includeLink || linkRemoved) && typed && purge.empty();
    AppendLog(std::format(L"Matching-name Move with mixed types: link={} prompts={}/{} shape={} disk={} typed={} hr=0x{:08X} purge='{}' passed={}.",
                          includeLink,
                          prompts,
                          expectedPrompts,
                          promptShape,
                          disk,
                          typed,
                          static_cast<unsigned long>(completion.hr),
                          purge,
                          passed));
    return passed;
}

constexpr std::wstring_view kSourceOnlyMoveRecycleDestroyPath = L"REDSALAMANDER_FILEOPS_RECYCLE_DESTROY_PATH";

[[nodiscard]] bool HasSourceOnlyMoveDestroyedDiagnostic(FolderWindow::FileOperationState& operations,
                                                        uint64_t taskId,
                                                        const std::filesystem::path& source,
                                                        const std::filesystem::path& destination) noexcept
{
    using State = FolderWindow::FileOperationState;
    std::vector<State::TaskDiagnosticEntry> diagnostics;
    operations.CollectDiagnostics(diagnostics);
    return std::ranges::count_if(diagnostics,
                                 [&](const auto& entry) noexcept
    {
        return entry.taskId == taskId && entry.severity == State::DiagnosticSeverity::Error && entry.status == COPYENGINE_E_RECYCLE_FORCE_NUKE &&
               entry.category == L"delete.recycle.destroyed" && entry.userText.messageId == IDS_FILEOPS_RECYCLE_DESTROYED &&
               entry.sourcePath == source.native() && entry.destinationPath == destination.native();
    }) == 1;
}

[[nodiscard]] bool RunMoveSourceRemovalWithWeakIdentitySelfTest(SelfTestState& state, const std::filesystem::path& root) noexcept
{
    using Task                            = FolderWindow::FileOperationState::Task;
    using Action                          = Task::ConflictAction;
    using Pane                            = FolderWindow::Pane;
    using Mode                            = FolderWindow::FileOperationState::ExecutionMode;
    const auto first                      = root / L"proved" / L"document.txt";
    const auto weak                       = root / L"weak" / first.filename();
    const auto destination                = root / L"destination" / first.filename();
    const auto recycled                   = std::filesystem::path(first.native() + L".selftest-recycled");
    constexpr std::string_view firstBytes = "one source";
    constexpr std::string_view weakBytes  = "two source";
    constexpr std::string_view savedBytes = "saved data";
    if (! RecreateEmptyDirectory(first.parent_path()) || ! RecreateEmptyDirectory(weak.parent_path()) || ! RecreateEmptyDirectory(destination.parent_path()) ||
        ! SelfTest::WriteTextFile(first, firstBytes) || ! SelfTest::WriteTextFile(weak, weakBytes) || ! SelfTest::WriteTextFile(destination, savedBytes))
        return false;

    const RedSalamander::TestSupport::ScopedEnvironmentVariable noFileId(kSelfTestEnvBindIdentityUnsupportedPath, weak.native());
    const RedSalamander::TestSupport::ScopedEnvironmentVariable recycleWitness(L"REDSALAMANDER_FILEOPS_RECYCLE_RENAME_WITNESS_PATH", first.native());
    const RedSalamander::TestSupport::ScopedEnvironmentVariable refuseWeakRecycle(L"REDSALAMANDER_FILEOPS_RECYCLE_LONG_PATH", weak.native());
    uint64_t taskId   = 0u;
    const auto retire = wil::scope_exit([&]() noexcept
    {
        if (taskId != 0u && CancelOutstandingSelfTestOperations(state.fileOps))
        {
            state.fileOps->DismissCompletedTask(taskId);
            state.fileOps->DebugRemoveDiagnosticsForTask(taskId);
            state.completedTasks.erase(taskId);
        }
    });
    // Both names map to the same destination. Admission keeps their collision decisions in selection order.
    const HRESULT admission = state.fileOps->AdmitOperation(FILESYSTEM_MOVE,
                                                            Pane::Left,
                                                            Pane::Right,
                                                            state.fsLocal,
                                                            {first, weak},
                                                            destination.parent_path(),
                                                            FILESYSTEM_FLAG_NONE,
                                                            false,
                                                            0u,
                                                            Mode::PerItem,
                                                            false,
                                                            state.fsLocal,
                                                            &taskId);
    if (admission != S_OK || taskId == 0u)
        return false;

    uint64_t generation = 0u;
    size_t questions    = 0u;
    bool expected       = true;
    const auto done     = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        auto* const task  = state.fileOps->FindTask(taskId);
        const auto prompt = TryGetConflictPromptCopy(task);
        if (task && prompt && prompt->generation != generation && ! prompt->metadataLoading && prompt->buttonsPublishable)
        {
            const bool firstQuestion = questions == 0u;
            expected          = expected && questions < 2u && prompt->bucket == Task::ConflictBucket::RegularFileExists &&
                                NavigationLocation::EqualsNoCase(prompt->sourcePath, firstQuestion ? first.native() : weak.native()) &&
                                NavigationLocation::EqualsNoCase(prompt->destinationPath, destination.native()) &&
                                prompt->comparison.size == FileOperations::ConflictSizeRelation::Same && PromptHasAction(*prompt, Action::DiscardSource) &&
                                (firstQuestion ? PromptHasAction(*prompt, Action::DiscardSourceSameSize)
                                               : PromptHasAction(*prompt, Action::Skip) && ! PromptHasAction(*prompt, Action::DiscardSourceSameSize) &&
                                                     ! PromptHasAction(*prompt, Action::DiscardSourceMatchingNames));
            const auto answer = ! expected ? Action::Cancel : firstQuestion ? Action::DiscardSourceSameSize : Action::Skip;
            if (! expected)
                AppendLog(std::format(L"Weak identity Move, question {}: bucket={}, one file={}, same size={}, matching names={}, skip={}.",
                                      questions + 1u,
                                      static_cast<unsigned int>(prompt->bucket),
                                      PromptHasAction(*prompt, Action::DiscardSource),
                                      PromptHasAction(*prompt, Action::DiscardSourceSameSize),
                                      PromptHasAction(*prompt, Action::DiscardSourceMatchingNames),
                                      PromptHasAction(*prompt, Action::Skip)));
            if (! task->SubmitConflictDecision(prompt->generation, answer, false))
            {
                expected = false;
                task->RequestCancel();
            }
            generation = prompt->generation;
            ++questions;
        }
        return state.completedTasks.contains(taskId) && ! state.fileOps->HasActiveOperations();
    },
        {.timeout = SelfTest::Scale(std::chrono::seconds(15)), .operationName = L"Move discard rule with an identity-less source"});
    if (! done.conditionMet)
        return false;

    wil::com_ptr<IFileSystemIO> io;
    if (! state.fsLocal.try_query_to(io.put()))
        return false;
    const auto holds = [&](const std::filesystem::path& path, std::string_view bytes) noexcept
    {
        std::string actual;
        return ReadFileTextFsIo(io, path, actual) && actual == bytes;
    };
    std::error_code error;
    const bool disk =
        ! std::filesystem::exists(first, error) && ! error && holds(recycled, firstBytes) && holds(weak, weakBytes) && holds(destination, savedBytes);
    const auto& result = state.completedTasks.at(taskId);
    const auto& items  = result.sourceItemResults;
    const bool typed   = result.hr == S_FALSE && result.alreadyThereSourceRemovedCount == 1u && result.bridgeStageCreateCount == 0u && items.size() == 2u &&
                         items[0] && items[0]->sourceDisposition == FileOperations::SourceDisposition::Removed &&
                         items[0]->publication == FileOperations::PublicationState::NotPublished && items[1] &&
                         items[1]->completion == FileOperations::ItemCompletion::Skipped &&
                         items[1]->sourceDisposition == FileOperations::SourceDisposition::Retained;
    const std::wstring purge = PurgeExpectedRecycledTestItems(0u);
    AppendLog(std::format(
        L"Move discard rule with an identity-less source: questions={} offers={} disk={} typed={} purge='{}'.", questions, expected, disk, typed, purge));
    return expected && questions == 2u && disk && typed && purge.empty();
}

[[nodiscard]] bool RunFileOperationNativeMoveSourceOnlySelfTest(SelfTestState& state) noexcept
{
    using Task   = FolderWindow::FileOperationState::Task;
    using Action = Task::ConflictAction;
    using Pane   = FolderWindow::Pane;
    using Mode   = FolderWindow::FileOperationState::ExecutionMode;
    enum class Shape : uint8_t
    {
        Root,
        AllDiscard,
        MatchingNames,
        DiscardAndSkip,
        DiscardAndRename,
        ChangedRoot,
        ChangedMergeChild,
        ReplacedDestination,
        DestinationOpenForWrite,
        MissingDestination,
        LateOccupant,
        RenameAndUnknown,
        RecycleDestroyed,
        RecycleRefusedMergeChild,
        RecycleTransientAccessDenied,
        RecycleTransientMissingBin,
        RepeatDiscard,
    };
    const auto root = state.tempRoot / L"native-source-only";
    wil::com_ptr<IFileSystemIO> io;
    if (! state.fsLocal.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup                 = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::string sourceBytes      = "Source document";
    const std::string destinationBytes = "Stored document";
    const std::string changedBytes(sourceBytes.size(), 'x');
    const auto hasBytes = [&](const std::filesystem::path& path, const std::string& expected) noexcept
    {
        std::string actual;
        return ReadFileTextFsIo(io, path, actual) && actual == expected;
    };

    constexpr unsigned long allDiscardLeaves = 16u;
    size_t index                             = 0u;
    for (const Shape shape : {Shape::Root,
                              Shape::AllDiscard,
                              Shape::MatchingNames,
                              Shape::DiscardAndSkip,
                              Shape::DiscardAndRename,
                              Shape::ChangedRoot,
                              Shape::ChangedMergeChild,
                              Shape::ReplacedDestination,
                              Shape::DestinationOpenForWrite,
                              Shape::MissingDestination,
                              Shape::LateOccupant,
                              Shape::RenameAndUnknown,
                              Shape::RecycleDestroyed,
                              Shape::RecycleRefusedMergeChild,
                              Shape::RecycleTransientAccessDenied,
                              Shape::RecycleTransientMissingBin,
                              Shape::RepeatDiscard})
    {
        const auto caseRoot                      = root / std::to_wstring(index++);
        const auto destParent                    = caseRoot / L"outgoing";
        const bool unknown                       = shape == Shape::RenameAndUnknown;
        const bool recycleDestroyed              = shape == Shape::RecycleDestroyed;
        const bool recycleRefused                = shape == Shape::RecycleRefusedMergeChild;
        const bool changedSource                 = shape == Shape::ChangedRoot || shape == Shape::ChangedMergeChild;
        const bool failedMergeChild              = shape == Shape::ChangedMergeChild || recycleRefused;
        const bool relocateSibling               = shape == Shape::DiscardAndRename || failedMergeChild;
        const bool replaceTarget                 = shape == Shape::ReplacedDestination;
        const bool removeTarget                  = shape == Shape::MissingDestination;
        const bool pinRefused                    = shape == Shape::DestinationOpenForWrite;
        const bool invalidated                   = changedSource || replaceTarget || removeTarget || pinRefused;
        const bool matchingNames                 = shape == Shape::MatchingNames;
        const bool discardAndSkip                = shape == Shape::DiscardAndSkip;
        const bool repeatDiscard                 = shape == Shape::RepeatDiscard;
        const bool merge                         = unknown || matchingNames || shape == Shape::AllDiscard || discardAndSkip || repeatDiscard || relocateSibling;
        const auto leafName                      = merge ? L"album" : L"alpha.txt";
        const auto selected                      = caseRoot / L"incoming" / leafName;
        const auto target                        = destParent / leafName;
        const auto first                         = merge ? selected / L"alpha.txt" : selected;
        const auto firstTarget                   = merge ? target / L"alpha.txt" : target;
        const auto second                        = selected / L"beta.txt";
        const auto secondTarget                  = target / L"beta.txt";
        const auto nested                        = selected / L"subfolder" / L"gamma.txt";
        const auto nestedTarget                  = target / L"subfolder" / L"gamma.txt";
        const auto previousTarget                = destParent / L"previous-target.txt";
        const std::string nestedDestinationBytes = "Existing item of a different size";
        if (! RecreateEmptyDirectory(first.parent_path()) || ! RecreateEmptyDirectory(firstTarget.parent_path()) ||
            ! WriteFileTextFsIo(io, first, sourceBytes) ||
            (shape != Shape::LateOccupant && ! unknown && ! WriteFileTextFsIo(io, firstTarget, destinationBytes)))
            return false;
        if (merge && (! WriteFileTextFsIo(io, second, sourceBytes) || (! relocateSibling && ! WriteFileTextFsIo(io, secondTarget, destinationBytes))))
            return false;

        const auto matchLastWrite = [](const std::filesystem::path& source, const std::filesystem::path& dest) noexcept
        {
            std::error_code error;
            const auto time = std::filesystem::last_write_time(source, error);
            if (error)
                return false;
            std::filesystem::last_write_time(dest, time, error);
            return ! error;
        };
        if ((shape == Shape::AllDiscard || invalidated) && ! matchLastWrite(first, firstTarget))
            return false;
        if ((discardAndSkip || repeatDiscard) && (! matchLastWrite(first, firstTarget) || ! matchLastWrite(second, secondTarget)))
            return false;
        std::vector<std::filesystem::path> repeatedTargets;
        if (shape == Shape::AllDiscard)
        {
            if (! matchLastWrite(second, secondTarget))
                return false;
            for (unsigned long leaf = 2u; leaf < allDiscardLeaves; ++leaf)
            {
                const auto name   = std::format(L"repeated-{:02}.txt", leaf);
                const auto source = selected / name;
                const auto dest   = target / name;
                if (! WriteFileTextFsIo(io, source, sourceBytes) || ! WriteFileTextFsIo(io, dest, destinationBytes) || ! matchLastWrite(source, dest))
                    return false;
                repeatedTargets.emplace_back(dest);
            }
        }

        std::error_code timestampError;
        const auto originalTime = std::filesystem::last_write_time(first, timestampError);
        if (timestampError)
            return false;
        if (matchingNames)
        {
            if (! RecreateEmptyDirectory(nested.parent_path()) || ! RecreateEmptyDirectory(nestedTarget.parent_path()) ||
                ! WriteFileTextFsIo(io, nested, sourceBytes) || ! WriteFileTextFsIo(io, nestedTarget, nestedDestinationBytes))
                return false;
            std::filesystem::last_write_time(firstTarget, originalTime + std::chrono::hours(24), timestampError);
            if (timestampError)
                return false;
            std::filesystem::last_write_time(secondTarget, originalTime - std::chrono::hours(24), timestampError);
            if (timestampError)
                return false;
        }
        uint64_t id = 0u;
        const RedSalamander::TestSupport::ScopedEnvironmentVariable lateOccupant(
            L"REDSALAMANDER_FILEOPS_NATIVE_MOVE_FILE_COLLISION_PATH",
            shape == Shape::LateOccupant ? std::optional<std::wstring_view>(target.native()) : std::nullopt);
        const RedSalamander::TestSupport::ScopedEnvironmentVariable destroyedSource(
            kSourceOnlyMoveRecycleDestroyPath, recycleDestroyed ? std::optional<std::wstring_view>(first.native()) : std::nullopt);
        const RedSalamander::TestSupport::ScopedEnvironmentVariable refusedRecycle(
            L"REDSALAMANDER_FILEOPS_RECYCLE_FAIL_DIRECTORY", recycleRefused ? std::optional<std::wstring_view>(selected.native()) : std::nullopt);
        constexpr std::wstring_view accessDeniedPath = L"REDSALAMANDER_FILEOPS_RECYCLE_FAIL_PATH";
        constexpr std::wstring_view missingBinPath   = L"REDSALAMANDER_FILEOPS_RECYCLE_UNAVAILABLE_PATH";
        const auto firstPath                         = std::optional<std::wstring_view>(first.native());
        const RedSalamander::TestSupport::ScopedEnvironmentVariable transientAccessDenied(
            accessDeniedPath, shape == Shape::RecycleTransientAccessDenied ? firstPath : std::nullopt);
        const RedSalamander::TestSupport::ScopedEnvironmentVariable transientMissingBin(missingBinPath,
                                                                                        shape == Shape::RecycleTransientMissingBin ? firstPath : std::nullopt);
        const auto restoreUnknownReceipt = wil::scope_exit([&]() noexcept
        {
            if (unknown)
                SetFileOpsManagedCleanupUnknownOutcomeForSelfTest(0u);
        });
        const auto retire                = wil::scope_exit([&]() noexcept
        {
            if (id != 0u && CancelOutstandingSelfTestOperations(state.fileOps))
            {
                state.fileOps->DismissCompletedTask(id);
                state.fileOps->DebugRemoveDiagnosticsForTask(id);
                state.completedTasks.erase(id);
            }
        });
        const auto started               = std::chrono::steady_clock::now();
        const HRESULT start              = state.fileOps->AdmitOperation(FILESYSTEM_MOVE,
                                                                         Pane::Left,
                                                                         Pane::Right,
                                                                         state.fsLocal,
                                                                         {selected},
                                                                         destParent,
                                                                         recycleRefused ? FILESYSTEM_FLAG_CONTINUE_ON_ERROR : FILESYSTEM_FLAG_NONE,
                                                                         false,
                                                                         0u,
                                                                         Mode::PerItem,
                                                                         false,
                                                                         state.fsLocal,
                                                                         &id);
        if (start != S_OK || id == 0u)
            return false;

        uint64_t lastGeneration = 0u;
        size_t prompts          = 0u;
        bool expectedQuestions  = true;
        bool changed            = false;
        bool discardedAlpha     = false;
        wil::unique_hfile interferingWriter;
        const auto done = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* const task  = state.fileOps->FindTask(id);
            const auto prompt = TryGetConflictPromptCopy(task);
            if (task && prompt && prompt->generation != lastGeneration && ! prompt->metadataLoading && prompt->buttonsPublishable)
            {
                const bool shouldSkip    = discardAndSkip && prompts != 0u;
                const Action anticipated = matchingNames                ? Action::DiscardSourceMatchingNames
                                           : shape == Shape::AllDiscard ? Action::DiscardSourceSameSizeAndDate
                                                                        : Action::DiscardSource;
                const bool offered       = PromptHasAction(prompt.value(), anticipated);
                expectedQuestions        = expectedQuestions && offered &&
                                           (merge || (! PromptHasAction(*prompt, Action::DiscardSourceMatchingNames) &&
                                                      ! PromptHasAction(*prompt, Action::DiscardSourceSameSizeAndDate)));
                if (discardAndSkip || repeatDiscard)
                {
                    // The unchecked action leaves another collision to answer. The checked
                    // action covers both equal-size, equal-date collisions in this selection.
                    const auto leaf    = std::filesystem::path(prompt->sourcePath).filename();
                    const bool isAlpha = leaf == first.filename();
                    const bool isBeta  = leaf == second.filename();
                    if (! shouldSkip)
                        discardedAlpha = isAlpha;
                    expectedQuestions = expectedQuestions && (isAlpha || isBeta) &&
                                        (shouldSkip ? prompts == 1u && isAlpha != discardedAlpha && PromptHasAction(*prompt, Action::Skip)
                                                    : prompt->applyToAllEligible && prompt->comparison.size == FileOperations::ConflictSizeRelation::Same &&
                                                          prompt->comparison.date == FileOperations::ConflictDateRelation::Same);
                }
                if (invalidated && ! changed)
                {
                    constexpr auto revisionFlags =
                        static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA | FILESYSTEM_BIND_READ_REVISION);
                    if (changedSource)
                    {
                        const std::wstring sourcePath = ToPluginPathText(first);
                        auto original                 = FileOperations::BindObjectAuthority(state.fsLocal.get(), sourcePath, L"local-win32", revisionFlags);
                        original.authority.boundObject.reset();
                        // The fixture writes through the selected name and verifies the stable file ID.
                        changed = SelfTest::WriteTextFile(first, changedBytes);
                        std::filesystem::last_write_time(first, originalTime, timestampError);
                        const auto written = FileOperations::BindObjectAuthority(state.fsLocal.get(), sourcePath, L"local-win32", revisionFlags);
                        changed = changed && ! timestampError && std::filesystem::last_write_time(first, timestampError) == originalTime && ! timestampError &&
                                  original.state == FileOperations::ObjectBindingState::Bound && written.state == FileOperations::ObjectBindingState::Bound &&
                                  original.authority.committedSizeBytes == changedBytes.size() && written.authority.committedSizeBytes == changedBytes.size() &&
                                  original.authority.identity.objectId == written.authority.identity.objectId &&
                                  original.authority.identity.revisionId != written.authority.identity.revisionId && hasBytes(first, changedBytes);
                    }
                    else if (pinRefused)
                    {
                        interferingWriter.reset(CreateFileW(firstTarget.c_str(),
                                                            FILE_WRITE_DATA,
                                                            FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                            nullptr,
                                                            OPEN_EXISTING,
                                                            FILE_ATTRIBUTE_NORMAL,
                                                            nullptr));
                        changed = static_cast<bool>(interferingWriter);
                    }
                    else
                    {
                        std::filesystem::rename(firstTarget, previousTarget, timestampError);
                        changed = ! timestampError && hasBytes(previousTarget, destinationBytes);
                        if (changed && replaceTarget)
                            changed = WriteFileTextFsIo(io, firstTarget, destinationBytes) && matchLastWrite(first, firstTarget);
                    }
                    expectedQuestions = expectedQuestions && changed;
                }
                if (unknown)
                {
                    expectedQuestions = expectedQuestions && hasBytes(firstTarget, sourceBytes);
                    SetFileOpsManagedCleanupUnknownOutcomeForSelfTest(1u);
                }
                const bool validAnswer =
                    offered && (! invalidated || changed) && (! discardAndSkip || expectedQuestions) && (! recycleDestroyed || prompts == 0u);
                if (task->SubmitConflictDecision(
                        prompt->generation, validAnswer ? (shouldSkip ? Action::Skip : anticipated) : Action::Cancel, invalidated || repeatDiscard))
                {
                    lastGeneration = prompt->generation;
                    ++prompts;
                }
            }
            return state.completedTasks.contains(id) && ! state.fileOps->HasActiveOperations();
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(15)), .operationName = L"Native Move source-only collision"});
        if (! done.conditionMet)
            return false;
        interferingWriter.reset();

        const auto& ended    = state.completedTasks.at(id);
        const auto* item     = ended.sourceItemResults.size() == 1u && ended.sourceItemResults.front() ? &ended.sourceItemResults.front().value() : nullptr;
        const bool retained  = unknown || discardAndSkip || invalidated || recycleRefused;
        const bool published = unknown || relocateSibling;
        const unsigned long discardCount = unknown || invalidated || recycleDestroyed || recycleRefused ? 0u
                                           : shape == Shape::AllDiscard                                 ? allDiscardLeaves
                                           : matchingNames                                              ? 3u
                                           : repeatDiscard                                              ? 2u
                                                                                                        : 1u;
        const size_t expectedPrompts     = discardAndSkip ? 2u : 1u;
        std::error_code error;
        const bool sourceMatches      = std::filesystem::exists(selected, error) == retained && ! error && (! unknown || hasBytes(second, sourceBytes)) &&
                                        (! discardAndSkip || (! std::filesystem::exists(discardedAlpha ? first : second, error) && ! error &&
                                                              hasBytes(discardedAlpha ? second : first, sourceBytes))) &&
                                        (! invalidated || (changed && hasBytes(first, changedSource ? changedBytes : sourceBytes))) &&
                                        (! recycleRefused || (hasBytes(first, sourceBytes) && ! std::filesystem::exists(second, error) && ! error));
        const bool firstTargetMatches = removeTarget ? ! std::filesystem::exists(firstTarget, error) && ! error
                                                     : hasBytes(firstTarget,
                                                                unknown                        ? sourceBytes
                                                                : shape == Shape::LateOccupant ? std::string{}
                                                                                               : destinationBytes);
        const bool targetMatches      = firstTargetMatches && (! (replaceTarget || removeTarget) || hasBytes(previousTarget, destinationBytes)) &&
                                        (! merge || hasBytes(secondTarget, relocateSibling ? sourceBytes : destinationBytes)) &&
                                        (! matchingNames || hasBytes(nestedTarget, nestedDestinationBytes)) &&
                                        std::ranges::all_of(repeatedTargets, [&](const auto& dest) noexcept { return hasBytes(dest, destinationBytes); });
        std::vector<FolderWindow::FileOperationState::CompletedTaskSummary> cards;
        state.fileOps->CollectCompletedTasks(cards);
        const auto card                  = std::ranges::find(cards, id, &FolderWindow::FileOperationState::CompletedTaskSummary::taskId);
        const std::wstring purge         = PurgeExpectedRecycledTestItems(discardCount);
        const HRESULT expectedItemStatus = unknown            ? HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)
                                           : invalidated      ? HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH)
                                           : recycleDestroyed ? COPYENGINE_E_RECYCLE_FORCE_NUKE
                                           : recycleRefused   ? E_ACCESSDENIED
                                           : retained         ? S_FALSE
                                                              : S_OK;
        // The root retains the exact failure. The task also accounts for the independent rename.
        const HRESULT expectedTaskStatus = failedMergeChild ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : expectedItemStatus;
        const auto expectedCompletion    = unknown                                             ? FileOperations::ItemCompletion::Indeterminate
                                           : invalidated || recycleDestroyed || recycleRefused ? FileOperations::ItemCompletion::Failed
                                           : retained                                          ? FileOperations::ItemCompletion::Skipped
                                                                                               : FileOperations::ItemCompletion::Completed;
        bool failedMergeMatches          = true;
        if (failedMergeChild)
        {
            std::vector<FolderWindow::FileOperationState::TaskDiagnosticEntry> diagnostics;
            state.fileOps->CollectDiagnostics(diagnostics);
            const auto failureCategory     = recycleRefused ? L"bridge.move.discardSource.recycleRefused" : L"bridge.move.discardSource.distinctnessChanged";
            const bool failedChildReported = std::ranges::any_of(diagnostics,
                                                                 [&](const auto& entry) noexcept
            {
                return entry.taskId == id && entry.category == failureCategory && entry.status == expectedItemStatus &&
                       std::filesystem::path(entry.sourcePath).filename() == first.filename() &&
                       std::filesystem::path(entry.destinationPath).filename() == firstTarget.filename();
            });
            failedMergeMatches = failedChildReported && item && item->walkedOutcomes && item->walkedOutcomes->completed == 1u &&
                                 item->walkedOutcomes->failed == 1u && item->walkedOutcomes->skipped == 0u && item->walkedOutcomes->indeterminate == 0u &&
                                 card != cards.end() && card->completedWorkItemCount == 1u && card->failedWorkItemCount == 1u &&
                                 card->skippedWorkItemCount == 0u && card->indeterminateWorkItemCount == 0u;
        }
        const bool typed =
            ended.hr == expectedTaskStatus && item && item->status == expectedItemStatus && item->completion == expectedCompletion && failedMergeMatches &&
            item->strategy == FileOperations::OperationStrategy::Native &&
            item->publication == (published ? FileOperations::PublicationState::Published : FileOperations::PublicationState::NotPublished) &&
            (unknown ? TakeFileOpsManagedCleanupUnknownOutcomeAttemptsForSelfTest() == 1u
                     : item->sourceDisposition == (retained ? FileOperations::SourceDisposition::Retained : FileOperations::SourceDisposition::Removed)) &&
            card != cards.end() && card->alreadyThereSourceRemovedCount == discardCount && ended.bridgeStageCreateCount == 0u &&
            (! invalidated || (card->skippedItemCount == 0u && card->failedItemCount > 0u)) &&
            (! recycleDestroyed || (GetEnvVarTrimmed(kSourceOnlyMoveRecycleDestroyPath).empty() && card->failedItemCount == 1u &&
                                    card->removedSourceCount == 1u && card->publishedItemCount == 0u && card->unknownSourceCount == 0u &&
                                    card->skippedItemCount == 0u && HasSourceOnlyMoveDestroyedDiagnostic(*state.fileOps, id, first, firstTarget))) &&
            (shape != Shape::RecycleTransientAccessDenied || GetEnvVarTrimmed(accessDeniedPath).empty()) &&
            (shape != Shape::RecycleTransientMissingBin || GetEnvVarTrimmed(missingBinPath).empty()) &&
            (! discardAndSkip || (card->skippedWorkItemCount == 1u && card->failedWorkItemCount == 0u));
        const bool passed = expectedQuestions && prompts == expectedPrompts && sourceMatches && targetMatches && typed && purge.empty();
        if (shape == Shape::AllDiscard)
            Debug::Perf::EmitDurationUs(L"FileOps.SelfTest.NativeCollisionRepeat",
                                        L"same-size-and-date merge",
                                        Debug::Perf::ElapsedUs(started),
                                        allDiscardLeaves,
                                        prompts,
                                        passed ? S_OK : E_FAIL);
        AppendLog(std::format(
            L"Native source-only Move shape {} status=0x{:08X} itemStatus=0x{:08X} prompts={} eligible={} source={} destination={} typed={} purge={}.",
            static_cast<unsigned int>(shape),
            static_cast<unsigned long>(ended.hr),
            static_cast<unsigned long>(item ? item->status : E_PENDING),
            prompts,
            expectedQuestions,
            sourceMatches,
            targetMatches,
            typed,
            purge));
        if (! passed)
            return false;
    }
    return RunMatchingNameRuleMixedKindsSelfTest(state, root / L"mixed-kinds") && RunMoveSourceRemovalWithWeakIdentitySelfTest(state, root / L"weak-identity");
}

[[nodiscard]] bool RunFileOperationSharedTransferSelfTests(SelfTestState& state, std::wstring& failure) noexcept
{
    using State = FolderWindow::FileOperationState;
    if (! LoadPlugins(state) || ! state.fsLocal)
        return false;
    wil::com_ptr<IFileSystemIO> io;
    if (FAILED(state.fsLocal->QueryInterface(IID_PPV_ARGS(io.addressof()))) || ! io)
        return false;
    const auto root = state.tempRoot / L"shared-parallel-transfers";
    if (! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    struct Scenario final
    {
        uint32_t limit;
        size_t jobs;
        size_t filesPerJob;
        FileSystemOperation operation;
        bool cancelLast;
        bool directoryIdsOnly = false;
    };
    size_t ordinal = 0u;
    for (const Scenario scenario : {Scenario{1u, 4u, 1u, FILESYSTEM_COPY, false},
                                    Scenario{4u, 4u, 1u, FILESYSTEM_COPY, false},
                                    Scenario{4u, 5u, 1u, FILESYSTEM_COPY, true},
                                    Scenario{4u, 2u, 4u, FILESYSTEM_COPY, false},
                                    Scenario{4u, 4u, 1u, FILESYSTEM_MOVE, false, true},
                                    Scenario{4u, 4u, 1u, FILESYSTEM_MOVE, false, false}})
    {
        const auto caseRoot    = root / std::format(L"case-{}", ++ordinal);
        const auto destination = caseRoot / L"studio-nas-movies";
        if (! RecreateEmptyDirectory(destination))
            return false;
        std::vector<std::filesystem::path> sources;
        std::vector<std::string> expected;
        for (size_t index = 0u; index < scenario.jobs * scenario.filesPerJob; ++index)
        {
            sources.push_back(caseRoot / L"exports" / std::format(L"Moonrise-{}.bin", index));
            expected.emplace_back();
            if (! WriteTestFile(sources.back(), 4u * 1024u * 1024u + index) || ! ReadFileTextFsIo(io, sources.back(), expected.back()))
                return false;
        }
        RedSalamander::TestSupport::ScopedEnvironmentVariable unsupportedIds(
            kSelfTestEnvBindIdentityUnsupportedPath, scenario.directoryIdsOnly ? std::nullopt : std::optional<std::wstring_view>(destination.native()));
        RedSalamander::TestSupport::ScopedEnvironmentVariable unsupportedDirectoryIds(
            L"REDSALAMANDER_FILEOPS_BIND_DIRECTORY_IDENTITY_UNSUPPORTED_PATH",
            scenario.directoryIdsOnly ? std::optional<std::wstring_view>(destination.native()) : std::nullopt);
        if (! State::DebugRunSharedTransfersForSelfTest(
                state.fsLocal.get(), sources, destination, scenario.operation, scenario.limit, scenario.filesPerJob, scenario.cancelLast, failure))
            return false;
        size_t published = 0u;
        for (size_t index = 0u; index < sources.size(); ++index)
        {
            const auto target = destination / sources[index].filename();
            if (GetFileAttributesW(target.c_str()) == INVALID_FILE_ATTRIBUTES)
            {
                if (! scenario.cancelLast)
                {
                    failure = L"Every successful shared transfer must publish its distinct new destination.";
                    return false;
                }
                continue;
            }
            ++published;
            std::string actual;
            const bool sourcePresent = GetFileAttributesW(sources[index].c_str()) != INVALID_FILE_ATTRIBUTES;
            if (! ReadFileTextFsIo(io, target, actual) || actual != expected[index] || sourcePresent != (scenario.operation == FILESYSTEM_COPY))
            {
                failure = L"Shared transfers must preserve exact file content, keep Copy sources, and remove only successfully published Move sources.";
                return false;
            }
        }
        if (published != sources.size() - (scenario.cancelLast ? scenario.filesPerJob : 0u))
        {
            failure = L"Canceling a queued transfer must omit exactly its unpublished files.";
            return false;
        }
        AppendLog(std::format(L"SharedTransfers: limit={} jobs={} filesPerJob={} operation={} cancelQueued={} directoryIdsOnly={} published={} passed=true",
                              scenario.limit,
                              scenario.jobs,
                              scenario.filesPerJob,
                              static_cast<unsigned int>(scenario.operation),
                              scenario.cancelLast,
                              scenario.directoryIdsOnly,
                              published));
    }
    return true;
}

namespace FileOperationItemResultReducerSelfTestInternal
{
[[nodiscard]] bool EnsureFolder(IFileSystem* fileSystem, const std::wstring_view path) noexcept
{
    if (fileSystem == nullptr || path.empty())
        return false;
    wil::com_ptr<IFileSystemDirectoryOperations> directoryOperations;
    if (FAILED(fileSystem->QueryInterface(IID_PPV_ARGS(directoryOperations.addressof()))) || ! directoryOperations)
        return false;
    const std::wstring pathText(path);
    const HRESULT hr = directoryOperations->CreateDirectory(pathText.c_str());
    return SUCCEEDED(hr) || hr == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
}

[[nodiscard]] bool WriteTextFile(IFileSystem* fileSystem, const std::wstring_view path, const std::string_view text) noexcept
{
    if (fileSystem == nullptr || path.empty() || text.size() > std::numeric_limits<unsigned long>::max())
        return false;
    wil::com_ptr<IFileSystemIO> fileSystemIo;
    if (FAILED(fileSystem->QueryInterface(IID_PPV_ARGS(fileSystemIo.addressof()))) || ! fileSystemIo)
        return false;
    const std::wstring pathText(path);
    wil::com_ptr<IFileWriter> writer;
    if (FAILED(fileSystemIo->CreateFileWriter(pathText.c_str(), FILESYSTEM_FLAG_NONE, writer.put())) || ! writer)
        return false;
    unsigned long written = 0u;
    return (text.empty() ||
            (SUCCEEDED(writer->Write(text.data(), static_cast<unsigned long>(text.size()), &written)) && written == static_cast<unsigned long>(text.size()))) &&
           SUCCEEDED(writer->Commit());
}
} // namespace FileOperationItemResultReducerSelfTestInternal

[[nodiscard]] bool RunFileOperationNativeMoveExpectedSourceTaskSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                        const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                        const std::filesystem::path& testRoot) noexcept
{
    using Task        = FolderWindow::FileOperationState::Task;
    using Completion  = FileOperations::ItemCompletion;
    using Publication = FileOperations::PublicationState;
    using Disposition = FileOperations::SourceDisposition;
    enum class Scenario
    {
        Unchanged,
        RegularReplacement,
        DirectoryReplacement,
        RegularReplacementAtCollision,
    };
    constexpr std::string_view original    = "original bytes";
    constexpr std::string_view replacement = "modified bytes";
    static_assert(original.size() == replacement.size());
    const auto root    = testRoot / L"native-move-expected-source";
    const auto move    = localFileSystem.try_query<IFileSystemMoveWithExpectedSource>();
    const auto binding = localFileSystem.try_query<IFileSystemObjectBinding>();
    const auto io      = localFileSystem.try_query<IFileSystemIO>();
    if (! move || ! binding || ! io || ! RecreateEmptyDirectory(root))
    {
        AppendLog(L"Native expected-source Move: Local capability or fixture root unavailable.");
        return false;
    }
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const auto holds   = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };

    const auto runToken = (static_cast<uint64_t>(GetCurrentProcessId()) << 32u) ^ GetTickCount64();
    const FileOperations::QualifiedEndpoint endpoint{
        .pluginId               = L"builtin/file-system",
        .instanceId             = L"host/default",
        .profileId              = L"local-win32",
        .rootId                 = L"local-test-volume",
        .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
        .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
    };
    for (const Scenario scenario : {Scenario::Unchanged, Scenario::RegularReplacement, Scenario::DirectoryReplacement, Scenario::RegularReplacementAtCollision})
    {
        const auto caseIndex                = static_cast<unsigned int>(scenario);
        const bool changed                  = scenario != Scenario::Unchanged;
        const bool collision                = scenario == Scenario::RegularReplacementAtCollision;
        const auto caseRoot                 = root / std::to_wstring(caseIndex);
        const auto source                   = caseRoot / L"source.bin";
        const auto parked                   = caseRoot / L"parked.bin";
        const auto marker                   = source / L"replacement-marker.bin";
        const auto destinationRoot          = caseRoot / L"destination";
        const auto destination              = destinationRoot / source.filename();
        constexpr std::string_view occupant = "untouched destination";
        if (! RecreateEmptyDirectory(destinationRoot) || ! WriteFileTextFsIo(io, source, original) ||
            (collision && ! WriteFileTextFsIo(io, destination, occupant)))
            return false;

        wil::com_ptr<IFileSystemBoundObject> expectedSource;
        constexpr auto bindFlags = static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA);
        if (binding->BindObject(source.c_str(), bindFlags, expectedSource.put()) != S_OK || ! expectedSource)
            return false;
        const auto admitted =
            collision ? FileOperations::CaptureReturnedObjectAuthority(expectedSource, endpoint.profileId) : FileOperations::ObjectBindingResult{};
        if (collision && (admitted.state != FileOperations::ObjectBindingState::Bound || admitted.authority.identity.objectId.empty()))
            return false;
        const auto inspectIdentity = [&](const std::filesystem::path& path, bool sameExpected) noexcept
        {
            wil::com_ptr<IFileSystemBoundObject> observed;
            BOOL same = FALSE;
            return binding->BindObject(path.c_str(), bindFlags, observed.put()) == S_OK && observed &&
                   expectedSource->IsSameObject(observed.get(), &same) == S_OK && (same != FALSE) == sameExpected;
        };
        if (changed)
        {
            std::error_code ec;
            const auto time = std::filesystem::last_write_time(source, ec);
            if (ec)
                return false;
            std::filesystem::rename(source, parked, ec);
            if (ec)
                return false;
            if (scenario != Scenario::DirectoryReplacement)
            {
                if (! WriteFileTextFsIo(io, source, replacement))
                    return false;
                std::filesystem::last_write_time(source, time, ec);
                if (ec || std::filesystem::last_write_time(source, ec) != time || ec || std::filesystem::file_size(source, ec) != original.size() || ec)
                    return false;
            }
            else if (! SelfTest::EnsureDirectory(source) || ! WriteFileTextFsIo(io, marker, replacement))
                return false;
        }

        FileOperations::TransferPlan plan{};
        plan.intent                         = FileOperations::TransferIntent::Move;
        plan.strategy                       = FileOperations::OperationStrategy::Native;
        plan.sourceEndpoint                 = endpoint;
        plan.destinationEndpoint            = endpoint;
        plan.selectedItems                  = {{.providerPath = source.native()}};
        plan.destination.providerFolderPath = destinationRoot.native();
        const auto plans                    = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(plan)}});
        auto taskStorage    = std::make_unique<Task>(fileOperations);
        Task& task          = *taskStorage;
        task._operation     = FILESYSTEM_MOVE;
        task._executionMode = collision ? FolderWindow::FileOperationState::ExecutionMode::PerItem : FolderWindow::FileOperationState::ExecutionMode::BulkItems;
        task._fileSystem    = localFileSystem;
        task._sourcePaths   = {source};
        task._taskId        = 0xE100'0000'0000'0000ull | ((runToken << 2u) & 0x00FF'FFFF'FFFF'FFFCull) | caseIndex;
        task._sourcePluginId           = endpoint.pluginId;
        task._sourcePluginShortId      = L"file";
        task._sourceInstanceContext    = endpoint.instanceId;
        task._sourcePathAttributesHint = {FILE_ATTRIBUTE_NORMAL};
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationRoot,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        task.MarkSourceItemsMutationPossible();
        const auto removeDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        FileSystemOptions options{};
        options.sizeBytes        = sizeof(options);
        options.moveMode         = FILESYSTEM_MOVE_NATIVE_ONLY;
        options.operationControl = &task;
        HRESULT result           = E_UNEXPECTED;
        bool collisionRefused    = false;
        {
            const auto deadline = std::chrono::steady_clock::now() + SelfTest::Scale(std::chrono::seconds(5));
            const std::jthread dismissUnexpectedPrompt([&](std::stop_token stop) noexcept
            {
                while (! stop.stop_requested())
                {
                    if (TryGetConflictPromptCopy(&task) || std::chrono::steady_clock::now() >= deadline)
                    {
                        task.RequestCancel();
                        return;
                    }
                    Sleep(2u);
                }
            });
            task._dbgCallbackActiveScopeCount.fetch_add(1u, std::memory_order_relaxed);
            const auto callbackScope = wil::scope_exit([&]() noexcept { task._dbgCallbackActiveScopeCount.fetch_sub(1u, std::memory_order_relaxed); });
            if (collision)
            {
                // Enter the real issue callback directly to isolate its discard-capture guard
                // from the separate source identity check performed before a provider rename.
                Task::PerItemCallbackCookie cookie(0u);
                cookie.operationDestinationPath    = destination.native();
                cookie.nativeMoveCollisionEndpoint = &endpoint;
                cookie.nativeMoveSourceIdentity    = &admitted.authority.identity;
                FileSystemIssueAction action       = FileSystemIssueAction::None;
                wil::com_ptr<IFileSystemBoundObject> expectedDestination;
                result           = task.FileSystemIssue(FILESYSTEM_MOVE,
                                                        source.c_str(),
                                                        destination.c_str(),
                                                        HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS),
                                                        &action,
                                                        expectedDestination.put(),
                                                        &options,
                                                        &cookie);
                collisionRefused = result == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) && action == FileSystemIssueAction::Cancel && ! expectedDestination &&
                                   ! cookie.nativeSourceRemoval && ! cookie.discardSourceRequested;
            }
            else
            {
                result =
                    move->MoveItemWithExpectedSource(source.c_str(), destination.c_str(), FILESYSTEM_FLAG_NONE, &options, &task, nullptr, expectedSource.get());
            }
        }
        if (collision)
        {
            const bool disk     = holds(parked, original) && inspectIdentity(parked, true) && holds(source, replacement) && inspectIdentity(source, false) &&
                                  holds(destination, occupant);
            const bool noPrompt = task._perf.conflictPromptCount == 0u && ! TryGetConflictPromptCopy(&task);
            AppendLog(std::format(L"Native expected-source Move collision: status=0x{:08X}, refused={}, no prompt={}, disk={}.",
                                  static_cast<unsigned long>(result),
                                  collisionRefused,
                                  noPrompt,
                                  disk));
            if (! collisionRefused || ! noPrompt || ! disk)
                return false;
            continue;
        }
        const HRESULT finalHr  = task.FinalizeTypedItemResults(result);
        const HRESULT expected = changed ? HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) : S_OK;
        const auto& builder    = task._sourceItemResultBuilders.front();
        const auto& item       = builder.terminal;
        const auto& receipt    = builder.mutation;
        const bool typed       = result == expected && finalHr == expected && builder.status == expected &&
                                 task._itemCompletedCallbackCount.load(std::memory_order_acquire) == 1u && task._perf.conflictPromptCount == 0u && receipt &&
                                 receipt->outcomeKnown == TRUE && receipt->mutationCommitted == (changed ? FALSE : TRUE) &&
                                 receipt->originalStillPresent == (changed ? TRUE : FALSE) && item && item->status == expected &&
                                 item->completion == (changed ? Completion::Failed : Completion::Completed) &&
                                 item->publication == (changed ? Publication::NotPublished : Publication::Published) &&
                                 item->sourceDisposition == (changed ? Disposition::Retained : Disposition::Removed);
        std::error_code ec;
        const bool absent = ! std::filesystem::exists(changed ? destination : source, ec) && ! ec;
        const bool disk   = absent && inspectIdentity(changed ? parked : destination, true) &&
                            (changed ? inspectIdentity(source, false) && holds(parked, original) &&
                                           holds(scenario == Scenario::RegularReplacement ? source : marker, replacement)
                                     : holds(destination, original));
        AppendLog(std::format(L"Native expected-source Move case {}: provider=0x{:08X}, final=0x{:08X}, receipt={}, disk={}.",
                              caseIndex,
                              static_cast<unsigned long>(result),
                              static_cast<unsigned long>(finalHr),
                              typed,
                              disk));
        if (! typed || ! disk)
            return false;
    }
    return true;
}

// Exercise the actual Local Native-Move producer -> Task callback -> dense finalizer seam
// when the admitted source disappears before the provider's first source read. ExecuteOperation
// is intentionally not involved: its final exact-source revalidation rejects an absent source
// before reaching the provider, so this fixture isolates the producer receipt contract. No rename
// was issued, so the item is a known failure with the real error (I30 fs-fileops#3, owner Q19).
[[nodiscard]] bool RunFileOperationNativeMoveMissingSourceTaskSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                       const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                       const std::filesystem::path& testRoot) noexcept
{
    using Task = FolderWindow::FileOperationState::Task;
    if (! localFileSystem || testRoot.empty())
        return false;

    const uint64_t runToken                 = (static_cast<uint64_t>(GetCurrentProcessId()) << 32u) ^ GetTickCount64();
    const std::filesystem::path root        = testRoot / std::format(L"native-move-missing-source-receipt-{:016X}", runToken);
    const std::filesystem::path source      = root / L"source.bin";
    const std::filesystem::path destination = root / L"destination";
    const std::filesystem::path moved       = destination / source.filename();
    if (! RecreateEmptyDirectory(root) || ! RecreateEmptyDirectory(destination) || ! WriteTestFile(source, 4096u))
    {
        AppendLog(L"Native-Move missing-source fixture: failed to create its private Local paths.");
        const bool removed = SelfTest::RemoveAll(root);
        std::error_code cleanupError;
        const bool remains = std::filesystem::exists(root, cleanupError);
        if (! removed || cleanupError || remains)
            AppendLog(std::format(
                L"Native-Move missing-source fixture setup cleanup failed (removed={}, remains={}, error={}).", removed, remains, cleanupError.value()));
        return false;
    }
    bool cleanupVerified = false;
    const auto cleanup   = wil::scope_exit([&]() noexcept
    {
        if (! cleanupVerified)
        {
            const bool removed = SelfTest::RemoveAll(root);
            std::error_code cleanupError;
            const bool remains = std::filesystem::exists(root, cleanupError);
            if (! removed || cleanupError || remains)
                AppendLog(std::format(
                    L"Native-Move missing-source fixture fallback cleanup failed (removed={}, remains={}, error={}).", removed, remains, cleanupError.value()));
        }
    });

    FileOperations::QualifiedEndpoint endpoint{
        .pluginId               = L"builtin/file-system",
        .instanceId             = L"host/default",
        .profileId              = L"local",
        .rootId                 = L"local-test-volume",
        .pathIdentity           = FileSystemPathIdentity{.pathTextStableIdentity = true,
                                                         .componentComparison    = FileSystemPathComponentComparison::OrdinalIgnoreCase,
                                                         .preferredSeparator     = L'\\',
                                                         .acceptedSeparators     = L"\\/",
                                                         .casePreserving         = true,
                                                         .caseOnlyRename         = FileSystemPathCaseOnlyRename::Supported},
        .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
    };
    FileOperations::TransferPlan plan{};
    plan.intent                         = FileOperations::TransferIntent::Move;
    plan.strategy                       = FileOperations::OperationStrategy::Native;
    plan.sourceEndpoint                 = endpoint;
    plan.destinationEndpoint            = endpoint;
    plan.selectedItems                  = {{.providerPath = source.native()}};
    plan.destination.providerFolderPath = destination.native();
    auto plans                          = std::make_shared<const FileOperations::FileOperationPlanGroup>(
        FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(plan)}});

    auto taskStorage = std::make_unique<Task>(fileOperations);
    Task& task       = *taskStorage;
    task.StorePlans(plans);
    task._operation             = FILESYSTEM_MOVE;
    task._executionMode         = FolderWindow::FileOperationState::ExecutionMode::BulkItems;
    task._fileSystem            = localFileSystem;
    task._sourcePaths           = {source};
    task._taskId                = 0xF000000000000000ull | (runToken & 0x0FFFFFFFFFFFFFFFull);
    task._sourcePluginId        = endpoint.pluginId;
    task._sourcePluginShortId   = L"file";
    task._sourceInstanceContext = endpoint.instanceId;
    task._perItemMaxConcurrency = 1u;
    task.InitializeAdmissionInputs(plans,
                                   {.fileSystem      = localFileSystem,
                                    .folder          = destination,
                                    .pluginId        = endpoint.pluginId,
                                    .pluginShortId   = L"file",
                                    .instanceContext = endpoint.instanceId});
    task._sourcePathAttributesHint = {GetFileAttributesW(source.c_str())};
    task.InitializeSourceItemResultBuilders();
    const auto removeFixtureDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
    if (task._sourcePathAttributesHint.front() == INVALID_FILE_ATTRIBUTES)
    {
        AppendLog(L"Native-Move missing-source fixture: source attributes were not captured before admission.");
        return false;
    }

    task.MarkSourceItemsMutationPossible();
    if (! DeleteFileW(MakeExtendedPathForSelfTest(source).c_str()))
    {
        AppendLog(std::format(L"Native-Move missing-source fixture: could not remove the source after the mutation gate (error {}).", GetLastError()));
        return false;
    }

    FileSystemOptions options{};
    options.sizeBytes              = sizeof(options);
    options.moveMode               = FILESYSTEM_MOVE_NATIVE_ONLY;
    options.operationControl       = &task;
    options.operationControlCookie = nullptr;
    HRESULT operationHr            = E_UNEXPECTED;
    {
        task._dbgCallbackActiveScopeCount.fetch_add(1u, std::memory_order_relaxed);
        const auto callbackScope = wil::scope_exit([&]() noexcept { task._dbgCallbackActiveScopeCount.fetch_sub(1u, std::memory_order_relaxed); });
        operationHr              = localFileSystem->MoveItem(source.c_str(), moved.c_str(), FILESYSTEM_FLAG_NONE, &options, &task, nullptr);
    }
    const HRESULT finalHr = task.FinalizeTypedItemResults(operationHr);

    const size_t builderCount   = task._sourceItemResultBuilders.size();
    const bool hasSingleBuilder = builderCount == 1u;
    const auto* builder         = hasSingleBuilder ? std::addressof(task._sourceItemResultBuilders.front()) : nullptr;
    const FileOperations::FileOperationItemResult* item =
        builder != nullptr && builder->terminal.has_value() ? std::addressof(builder->terminal.value()) : nullptr;
    const std::optional<FileSystemItemMutationResult>* receipt = builder != nullptr ? std::addressof(builder->mutation) : nullptr;
    const HRESULT callbackStatus                               = builder != nullptr ? builder->status.value_or(S_OK) : E_UNEXPECTED;
    std::error_code ec;
    const bool sourceAbsent = ! std::filesystem::exists(source, ec) && ! ec;
    ec.clear();
    const bool destinationAbsent     = ! std::filesystem::exists(moved, ec) && ! ec;
    const bool providerMissingSource = operationHr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || operationHr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
    const bool matches = hasSingleBuilder && providerMissingSource && finalHr == operationHr && item != nullptr &&
                         item->completion == FileOperations::ItemCompletion::Failed && item->publication == FileOperations::PublicationState::NotPublished &&
                         item->sourceDisposition == FileOperations::SourceDisposition::Retained && item->status == operationHr &&
                         task._itemCompletedCallbackCount.load(std::memory_order_acquire) == 1u && callbackStatus == operationHr && receipt != nullptr &&
                         receipt->has_value() && receipt->value().outcomeKnown == TRUE && receipt->value().mutationCommitted == FALSE &&
                         receipt->value().originalStillPresent == TRUE && task._perf.conflictPromptCount == 0u && sourceAbsent && destinationAbsent;
    if (! matches)
    {
        AppendLog(std::format(L"Native-Move missing-source mismatch: operation=0x{:08X} final=0x{:08X} callback=0x{:08X} callbacks={} builders={} item={} "
                              L"itemStatus=0x{:08X} receipt={}/{}/{} prompts={} sourceAbsent={} destinationAbsent={}",
                              static_cast<unsigned long>(operationHr),
                              static_cast<unsigned long>(finalHr),
                              static_cast<unsigned long>(callbackStatus),
                              task._itemCompletedCallbackCount.load(std::memory_order_acquire),
                              builderCount,
                              item ? static_cast<unsigned>(item->completion) : UINT_MAX,
                              item ? static_cast<unsigned long>(item->status) : 0ul,
                              receipt != nullptr && receipt->has_value() ? static_cast<int>(receipt->value().outcomeKnown) : -1,
                              receipt != nullptr && receipt->has_value() ? static_cast<int>(receipt->value().mutationCommitted) : -1,
                              receipt != nullptr && receipt->has_value() ? static_cast<int>(receipt->value().originalStillPresent) : -1,
                              task._perf.conflictPromptCount,
                              sourceAbsent,
                              destinationAbsent));
    }
    else
    {
        AppendLog(L"Local missing-source producer and finalizer: provider callback reported a known no-commit; final result is a Failed item with the "
                  L"real error, no prompt and no destination mutation.");
    }
    fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
    std::error_code cleanupError;
    const bool removed    = SelfTest::RemoveAll(root);
    const bool rootAbsent = ! std::filesystem::exists(root, cleanupError) && ! cleanupError;
    cleanupVerified       = rootAbsent;
    if (! removed || ! rootAbsent)
    {
        AppendLog(std::format(
            L"Native-Move missing-source fixture checked cleanup failed (removed={}, rootAbsent={}, error={}).", removed, rootAbsent, cleanupError.value()));
        return false;
    }
    return matches && RunFileOperationNativeMoveExpectedSourceTaskSelfTest(fileOperations, localFileSystem, testRoot);
}

// A queued Move retains its admission while another actor removes the selected source. Exercise
// the production per-item guard, finalizer and completed projection without a worker or UI input.
[[nodiscard]] bool RunFileOperationQueuedMissingSourceTaskSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                   const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                   const std::filesystem::path& testRoot) noexcept
{
    using State          = FolderWindow::FileOperationState;
    const uint64_t token = (static_cast<uint64_t>(GetCurrentProcessId()) << 32u) ^ GetTickCount64();
    const auto root      = testRoot / std::format(L"queued-move-missing-source-{:016X}", token);
    if (! localFileSystem || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    size_t ordinal     = 0u;
    bool passed        = true;
    for (const auto strategy : {FileOperations::OperationStrategy::Native, FileOperations::OperationStrategy::Managed})
    {
        for (const bool directory : {false, true})
        {
            for (unsigned int variant = 0u; variant < 3u; ++variant)
            {
                const bool missingSource          = variant != 2u;
                const bool unsupportedDestination = variant != 0u;
                if (! missingSource && strategy == FileOperations::OperationStrategy::Native)
                    continue;
                const auto caseRoot    = root / std::format(L"case-{}", ++ordinal);
                const auto source      = caseRoot / (directory ? L"source-folder" : L"source.bin");
                const auto destination = caseRoot / L"destination";
                if (! RecreateEmptyDirectory(caseRoot) || ! RecreateEmptyDirectory(destination) ||
                    ! (directory ? RecreateEmptyDirectory(source) : WriteTestFile(source, 4096u)))
                    return false;
                RedSalamander::TestSupport::ScopedEnvironmentVariable identitySupport(
                    kSelfTestEnvBindIdentityUnsupportedPath, unsupportedDestination ? std::optional<std::wstring_view>(destination.native()) : std::nullopt);
                FileOperations::QualifiedEndpoint endpoint{
                    .pluginId               = L"builtin/file-system",
                    .instanceId             = L"host/default",
                    .profileId              = L"local",
                    .rootId                 = L"local-test-volume",
                    .pathIdentity           = FileSystemPathIdentity{.pathTextStableIdentity = true,
                                                                     .componentComparison    = FileSystemPathComponentComparison::OrdinalIgnoreCase,
                                                                     .preferredSeparator     = L'\\',
                                                                     .acceptedSeparators     = L"\\/",
                                                                     .casePreserving         = true,
                                                                     .caseOnlyRename         = FileSystemPathCaseOnlyRename::Supported},
                    .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
                };
                FileOperations::TransferPlan transfer{};
                transfer.intent                         = FileOperations::TransferIntent::Move;
                transfer.strategy                       = strategy;
                transfer.sourceEndpoint                 = endpoint;
                transfer.destinationEndpoint            = endpoint;
                transfer.selectedItems                  = {{.providerPath = source.native()}};
                transfer.destination.providerFolderPath = destination.native();
                const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
                    FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
                auto storage = std::make_unique<State::Task>(fileOperations);
                auto& task   = *storage;
                task._taskId = 0xD000000000000000ull | ((token + ordinal) & 0x0FFFFFFFFFFFFFFFull);
                task._admissionKey.store(task._taskId, std::memory_order_release);
                task._operation                = FILESYSTEM_MOVE;
                task._executionMode            = State::ExecutionMode::PerItem;
                task._fileSystem               = localFileSystem;
                task._sourcePaths              = {source};
                task._sourcePluginId           = endpoint.pluginId;
                task._sourcePluginShortId      = L"file";
                task._sourceInstanceContext    = endpoint.instanceId;
                task._sourcePathAttributesHint = {GetFileAttributesW(source.c_str())};
                task._perItemMaxConcurrency    = 1u;
                task.InitializeAdmissionInputs(plans,
                                               {.fileSystem      = localFileSystem,
                                                .folder          = destination,
                                                .pluginId        = endpoint.pluginId,
                                                .pluginShortId   = L"file",
                                                .instanceContext = endpoint.instanceId});
                task.InitializeSourceItemResultBuilders();
                const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
                if (FAILED(task.PrepareMutationInterlockScopes()) || (missingSource && ! SelfTest::RemoveAll(source)))
                    return false;
                // Exercise the retained-source guard used by a replacement admission as well:
                // positive absence must not be rewritten as a generic changed-source failure.
                if (missingSource && unsupportedDestination)
                    task._admissionKey.store(task._taskId + ordinal, std::memory_order_release);
                const HRESULT executeHr = task.ExecuteOperation();
                const HRESULT finalHr   = task.FinalizeTypedItemResults(executeHr);
                task._resultHr.store(finalHr, std::memory_order_release);
                const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
                std::error_code sourceError;
                std::error_code destinationError;
                const bool sourceAbsent      = ! std::filesystem::exists(source, sourceError) && ! sourceError;
                const bool destinationAbsent = ! std::filesystem::exists(destination / source.filename(), destinationError) && ! destinationError;
                const bool missingError      = executeHr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || executeHr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
                const auto& item             = task._sourceItemResultBuilders.front().terminal;
                const auto missingText       = LoadStringResource(nullptr, IDS_FILEOPS_DIAG_SOURCE_MISSING);
                const bool matches =
                    (missingSource ? missingError : executeHr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)) && finalHr == executeHr &&
                    summary.publishedItemCount == 0u && summary.removedSourceCount == 0u && summary.retainedSourceCount == (missingSource ? 0u : 1u) &&
                    summary.unknownSourceCount == 0u && summary.missingSourceCount == (missingSource ? 1u : 0u) &&
                    summary.retainedSourcePaths.empty() == missingSource && summary.indeterminateItemCount == 0u && item.has_value() &&
                    item->sourceDisposition == (missingSource ? FileOperations::SourceDisposition::Missing : FileOperations::SourceDisposition::Retained) &&
                    item->completion == FileOperations::ItemCompletion::Failed && (summary.lastDiagnosticMessage == missingText) == missingSource &&
                    sourceAbsent == missingSource && destinationAbsent && task._perf.conflictPromptCount == 0u &&
                    task._itemCompletedCallbackCount.load(std::memory_order_acquire) == 0u;
                AppendLog(std::format(
                    L"Queued Move missing source: strategy={} folder={} missing={} identityUnsupported={} execute=0x{:08X} final=0x{:08X} kept={} unknown={} "
                    L"sourceAbsent={} destinationAbsent={} passed={}",
                    static_cast<unsigned>(strategy),
                    directory,
                    missingSource,
                    unsupportedDestination,
                    static_cast<unsigned long>(executeHr),
                    static_cast<unsigned long>(finalHr),
                    summary.retainedSourceCount,
                    summary.unknownSourceCount,
                    sourceAbsent,
                    destinationAbsent,
                    matches));
                passed = matches && passed;
            }
        }
    }
    return passed;
}

// Reproduce an existing-file Managed Move to a location without FileIdInfo. The guard must
// retain both byte streams and explain the collision in the card and Issues, including after
// an aggregate task.result and a live language change. Negative controls must not invent a collision.
[[nodiscard]] bool RunFileOperationUnverifiableDestinationCollisionSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                            const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                            const std::filesystem::path& testRoot) noexcept
{
    using State = FolderWindow::FileOperationState;
    wil::com_ptr<IFileSystemIO> io;
    const auto root = testRoot / L"unverifiable-destination-collision";
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    Localization::LanguagePreference previousLanguage{};
    if (g_settings.ui.has_value() && ! g_settings.ui->language.empty() && g_settings.ui->language != L"system")
        previousLanguage = {Localization::LanguagePreferenceKind::Culture, g_settings.ui->language};
    const auto restoreLanguage = wil::scope_exit([&]() noexcept { static_cast<void>(Localization::ApplyLanguagePreference(previousLanguage)); });
    bool passed                = true;
    for (unsigned int variant = 0u; variant < 7u; ++variant)
    {
        // With a fresh destination, fail the source inspection both on a bound
        // file and on a share without IDs. Neither may ever open a stage.
        const bool inspectionFails   = variant >= 5u;
        const bool destinationExists = variant != 3u && ! inspectionFails;
        const bool sourceUnsupported = variant == 4u || variant == 6u;
        const bool expectCollision   = destinationExists && ! sourceUnsupported;
        const auto caseRoot          = root / std::format(L"case-{}", variant);
        const auto source            = caseRoot / L"source" / L"file.bin";
        const auto destinationFolder = caseRoot / L"destination";
        const auto destination       = destinationFolder / source.filename();
        const std::string sourceBytes(97u, 's');
        const std::string destinationBytes(97u, variant == 1u ? 's' : 'd');
        if (! RecreateEmptyDirectory(source.parent_path()) || ! RecreateEmptyDirectory(destinationFolder) || ! WriteFileTextFsIo(io, source, sourceBytes) ||
            (destinationExists && ! WriteFileTextFsIo(io, destination, destinationBytes)))
            return false;
        const auto injectionPath = sourceUnsupported ? source : inspectionFails ? caseRoot / L"unused" : variant <= 1u ? destination : destinationFolder;
        const RedSalamander::TestSupport::ScopedEnvironmentVariable inspectionPath(
            L"REDSALAMANDER_FILEOPS_METADATA_INSPECT_FAIL_PATH", inspectionFails ? std::optional<std::wstring_view>(source.native()) : std::nullopt);
        const RedSalamander::TestSupport::ScopedEnvironmentVariable inspectionFired(L"REDSALAMANDER_FILEOPS_METADATA_INSPECT_FAIL_FIRED", std::nullopt);
        RedSalamander::TestSupport::ScopedEnvironmentVariable identitySupport(kSelfTestEnvBindIdentityUnsupportedPath, injectionPath.native());
        FileOperations::QualifiedEndpoint endpoint{
            .pluginId               = L"builtin/file-system",
            .instanceId             = L"host/default",
            .profileId              = L"local",
            .rootId                 = L"local-test-volume",
            .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
            .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
        };
        FileOperations::TransferPlan transfer{};
        transfer.intent              = FileOperations::TransferIntent::Move;
        transfer.strategy            = FileOperations::OperationStrategy::Managed;
        transfer.sourceEndpoint      = endpoint;
        transfer.destinationEndpoint = endpoint;
        // Cases 0-4 intentionally lack publication proof. For both inspection faults, admit
        // the Managed route with Local read-back so even a source without IDs reaches inspection.
        transfer.destinationEndpoint.verificationHostReadback = inspectionFails;
        transfer.selectedItems                                = {{.providerPath = source.native()}};
        transfer.destination.providerFolderPath               = destinationFolder.native();
        const auto plans                                      = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._taskId        = 0x7E57'B607'0000'0000ull + variant;
        task._operation     = FILESYSTEM_MOVE;
        task._executionMode = State::ExecutionMode::PerItem;
        // Keep a failed item receipt for these noninteractive safety checks. The default
        // recovery question would require a user Skip or a stop that changes that receipt.
        task._flags                    = inspectionFails ? FILESYSTEM_FLAG_CONTINUE_ON_ERROR : FILESYSTEM_FLAG_NONE;
        task._fileSystem               = localFileSystem;
        task._sourcePaths              = {source};
        task._sourcePluginId           = endpoint.pluginId;
        task._sourcePluginShortId      = L"file";
        task._sourceInstanceContext    = endpoint.instanceId;
        task._sourcePathAttributesHint = {GetFileAttributesW(source.c_str())};
        task._perItemMaxConcurrency    = 1u;
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationFolder,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;
        const auto started = GetTickCount64();
        std::atomic<bool> unexpectedPrompt{false};
        HRESULT executeHr = E_PENDING;
        {
            const std::jthread rejectUnexpectedPrompt([&](std::stop_token stop) noexcept
            {
                while (! stop.stop_requested())
                {
                    if (TryGetConflictPromptCopy(&task))
                    {
                        unexpectedPrompt.store(true, std::memory_order_release);
                        task.RequestCancel();
                        return;
                    }
                    Sleep(2);
                }
            });
            executeHr = task.ExecuteOperation();
        }
        const HRESULT finalHr = task.FinalizeTypedItemResults(executeHr);
        task._resultHr.store(finalHr, std::memory_order_release);
        if (inspectionFails)
        {
            wchar_t fired[2]{};
            std::string bytes;
            std::error_code error;
            std::vector<State::TaskDiagnosticEntry> diagnostics;
            fileOperations.CollectDiagnostics(diagnostics);
            const auto reportedFault = [&](std::wstring_view category, bool requireTarget) noexcept
            {
                return std::ranges::any_of(diagnostics,
                                           [&](const auto& entry) noexcept
                {
                    return entry.taskId == task._taskId && entry.severity == State::DiagnosticSeverity::Error && entry.category == category &&
                           entry.status == HRESULT_FROM_WIN32(ERROR_READ_FAULT) && entry.sourcePath == source.native() &&
                           (! requireTarget || entry.destinationPath == destination.native());
                });
            };
            const bool readFault = reportedFault(L"bridge.metadata.inspect", true) && ! reportedFault(L"item.continueOnError", false);
            const auto& item     = task._sourceItemResultBuilders.front().terminal;
            const auto summary   = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
            const bool firedNow  = GetEnvironmentVariableW(L"REDSALAMANDER_FILEOPS_METADATA_INSPECT_FAIL_FIRED", fired, 2u) == 1u && fired[0] == L'1';
            const bool noPrompt  = ! unexpectedPrompt.load(std::memory_order_acquire) && task._perf.conflictPromptCount == 0u;
            const bool diskSafe = ReadFileTextFsIo(io, source, bytes) && bytes == sourceBytes && std::filesystem::is_empty(destinationFolder, error) && ! error;
            const bool typed    = item && item->status == HRESULT_FROM_WIN32(ERROR_READ_FAULT) && item->completion == FileOperations::ItemCompletion::Failed &&
                                  item->publication == FileOperations::PublicationState::NotPublished &&
                                  item->sourceDisposition == FileOperations::SourceDisposition::Retained && summary.failedItemCount == 1u &&
                                  summary.skippedItemCount == 0u && summary.publishedItemCount == 0u && summary.removedSourceCount == 0u;
            const bool safe     = firedNow && readFault && noPrompt && diskSafe && typed && executeHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) &&
                                  finalHr == HRESULT_FROM_WIN32(ERROR_READ_FAULT) && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 0u;
            AppendLog(std::format(L"Metadata inspection failed without publication or removal. By name={} execute=0x{:08X} final=0x{:08X} "
                                  L"injected={} readFault={} noPrompt={} diskSafe={} typed={} passed={}",
                                  sourceUnsupported,
                                  static_cast<unsigned long>(executeHr),
                                  static_cast<unsigned long>(finalHr),
                                  firedNow,
                                  readFault,
                                  noPrompt,
                                  diskSafe,
                                  typed,
                                  safe));
            passed = passed && safe;
            continue;
        }
        task.LogDiagnostic(State::DiagnosticSeverity::Error, finalHr, L"task.result", L"Aggregate failure.");
        unsigned long warnings = 0u;
        unsigned long errors   = 0u;
        std::wstring runningNote;
        fileOperations.CollectTaskDiagnosticSnapshot(task._taskId, warnings, errors, runningNote);
        // I63 B5: the trailing task.result restates the item's own Error and is not counted again.
        const bool restatedResultCountedOnce = expectCollision ? errors == 1u : errors <= 1u;
        const auto summary                   = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        Debug::Perf::EmitValue(L"FileOps.SelfTest.UnverifiableDestinationCollisionMs", GetTickCount64() - started, finalHr);
        std::string actualSource;
        std::string actualDestination;
        std::error_code error;
        const bool destinationPreserved = destinationExists ? ReadFileTextFsIo(io, destination, actualDestination) && actualDestination == destinationBytes
                                                            : ! std::filesystem::exists(destination, error) && ! error;
        const bool matches =
            executeHr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) && finalHr == executeHr && ReadFileTextFsIo(io, source, actualSource) &&
            actualSource == sourceBytes && destinationPreserved && ! unexpectedPrompt.load(std::memory_order_acquire) && summary.publishedItemCount == 0u &&
            summary.removedSourceCount == 0u && summary.retainedSourceCount == 1u && summary.unknownSourceCount == 0u && task._perf.conflictPromptCount == 0u &&
            task._itemCompletedCallbackCount.load(std::memory_order_acquire) == 0u && restatedResultCountedOnce &&
            (summary.lastDiagnosticMessage == LoadStringResource(nullptr, IDS_FILEOPS_DIAG_DESTINATION_EXISTS_UNVERIFIABLE)) == expectCollision &&
            (! expectCollision || (runningNote == summary.lastDiagnosticMessage && summary.lastProblem.has_value() &&
                                   summary.lastProblem.value().userText.messageId == IDS_FILEOPS_DIAG_DESTINATION_EXISTS_UNVERIFIABLE));
        AppendLog(std::format(L"Unverifiable destination collision: case={} exists={} sameBytes={} sourceUnsupported={} hr=0x{:08X} preserved={} "
                              L"errors={} passed={} note='{}'",
                              variant,
                              destinationExists,
                              sourceBytes == destinationBytes,
                              sourceUnsupported,
                              static_cast<unsigned long>(finalHr),
                              destinationPreserved && actualSource == sourceBytes,
                              errors,
                              matches,
                              summary.lastDiagnosticMessage));
        passed = matches && passed;
        if (expectCollision)
        {
            for (const std::wstring_view culture : {L"fr-FR", L"en-US"})
            {
                if (FAILED(Localization::ApplyLanguagePreference({Localization::LanguagePreferenceKind::Culture, std::wstring(culture)})))
                    return false;
                const std::wstring expected = LoadStringResource(nullptr, IDS_FILEOPS_DIAG_DESTINATION_EXISTS_UNVERIFIABLE);
                const bool localized        = ! expected.empty() && State::FormatCompletedLastNote(summary) == expected && summary.lastProblem.has_value() &&
                                              State::FormatIssueProblemText(summary.lastProblem.value()) == expected;
                AppendLog(std::format(
                    L"Unverifiable destination collision: case={} culture={} completed/Issues={} expected='{}'", variant, culture, localized, expected));
                passed = localized && passed;
            }
        }
    }
    return passed;
}

// I63 B3: the engine's comparison of the incoming item with the existing one, and the words the
// card and the decision mirror share for it.
namespace ConflictComparisonContract
{
using FileOperations::CompareConflictItems;
using FileOperations::ConflictDateRelation;
using FileOperations::ConflictSizeRelation;
inline constexpr __int64 kSecond = 10'000'000ll;
inline constexpr __int64 kHour   = 3'600ll * kSecond;
inline constexpr __int64 kBase   = 134'000'000'000'000'000ll;
static_assert(CompareConflictItems(true, 5u, kBase, true, 5u, kBase).date == ConflictDateRelation::Same);
static_assert(CompareConflictItems(true, 5u, kBase, true, 5u, kBase).size == ConflictSizeRelation::Same);
// Two seconds is the coarsest stored timestamp: inside it the dates are the same, in either direction.
static_assert(CompareConflictItems(true, 5u, kBase + 2 * kSecond, true, 5u, kBase).date == ConflictDateRelation::Same);
static_assert(CompareConflictItems(true, 5u, kBase, true, 5u, kBase + 2 * kSecond).date == ConflictDateRelation::Same);
static_assert(CompareConflictItems(true, 5u, kBase + 3 * kSecond, true, 5u, kBase).date == ConflictDateRelation::Newer);
static_assert(CompareConflictItems(true, 5u, kBase, true, 5u, kBase + 3 * kSecond).date == ConflictDateRelation::Older);
// One hour apart is its own class only with equal sizes; otherwise it is an ordinary newer or older.
static_assert(CompareConflictItems(true, 5u, kBase + kHour + kSecond, true, 5u, kBase).date == ConflictDateRelation::OneHourApart);
static_assert(CompareConflictItems(true, 5u, kBase, true, 5u, kBase + kHour - kSecond).date == ConflictDateRelation::OneHourApart);
static_assert(CompareConflictItems(true, 6u, kBase + kHour, true, 5u, kBase).date == ConflictDateRelation::Newer);
static_assert(CompareConflictItems(false, 0u, kBase + kHour, true, 5u, kBase).date == ConflictDateRelation::Newer);
static_assert(CompareConflictItems(true, 5u, kBase + 2 * kHour, true, 5u, kBase).date == ConflictDateRelation::Newer);
// Unknown facts stay unknown; nothing is guessed.
static_assert(CompareConflictItems(true, 5u, 0, true, 5u, kBase).date == ConflictDateRelation::Unknown);
static_assert(CompareConflictItems(false, 0u, kBase, true, 5u, kBase).size == ConflictSizeRelation::Unknown);
static_assert(CompareConflictItems(true, 9u, kBase, true, 5u, kBase).size == ConflictSizeRelation::Larger);
static_assert(CompareConflictItems(true, 3u, kBase, true, 5u, kBase).size == ConflictSizeRelation::Smaller);
} // namespace ConflictComparisonContract

[[nodiscard]] bool RunFileOperationPermissionFactsSelfTest(FolderWindow::FileOperationState& owner) noexcept
{
    using State = FolderWindow::FileOperationState;
    State::Task task(owner);
    task._sourcePaths   = {L"a", L"b", L"folder"};
    task._executionMode = State::ExecutionMode::PerItem;
    std::scoped_lock lock(task._conflictArbiter.mutex);
    auto& prompt  = task._conflictArbiter.prompt;
    prompt.bucket = State::Task::ConflictBucket::AccessDenied;
    task._perItemCompletedItems.store(1u, std::memory_order_relaxed);
    const auto pending = task.GetPromptItemCountLocked();
    if (pending != 2u)
        return false;
    FileOperations::ConflictPromptTextFacts facts{};
    facts.bucket             = static_cast<uint8_t>(prompt.bucket);
    facts.factItemCountKnown = true;
    facts.factItemCount      = *pending;
    const auto text          = FileOperations::BuildConflictPromptFactText(facts);
    if (text.empty() || text != FormatStringResource(nullptr, IDS_FMT_FILEOPS_PENDING_SELECTION, 2u))
        return false;
    task._perItemCompletedItems.store(2u, std::memory_order_relaxed);
    if (task.GetPromptItemCountLocked() != 1u)
        return false;
    task._executionMode = State::ExecutionMode::BulkItems;
    if (task.GetPromptItemCountLocked())
        return false;
    prompt.bucket             = State::Task::ConflictBucket::MetadataLoss;
    prompt.factItemCountKnown = true;
    prompt.factItemCount      = 42u;
    return task.GetPromptItemCountLocked() == 42u;
}

[[nodiscard]] bool RunFileOperationConflictComparisonTextSelfTest() noexcept
{
    using FileOperations::ConflictDateRelation;
    using FileOperations::ConflictSizeRelation;
    const std::wstring newer   = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_NEWER);
    const std::wstring older   = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_OLDER);
    const std::wstring larger  = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_LARGER);
    const std::wstring smaller = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_SMALLER);
    const std::wstring sameDay = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_SAME_DATE);
    const std::wstring sameLen = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_SAME_SIZE);
    const std::wstring sameAll = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_SAME_SIZE_AND_DATE);
    const std::wstring oneHour = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_ONE_HOUR_APART);
    if (newer.empty() || older.empty() || larger.empty() || smaller.empty() || sameDay.empty() || sameLen.empty() || sameAll.empty() || oneHour.empty())
        return false;
    const auto has = [](const std::wstring& text, const std::wstring& word) noexcept { return text.find(word) != std::wstring::npos; };

    FileOperations::ConflictPromptTextFacts facts{};
    facts.operation       = FILESYSTEM_MOVE;
    facts.bucket          = static_cast<uint8_t>(FileOperations::ConflictClass::RegularFileExists);
    facts.sourceItem      = {.available = true, .sizeKnown = true, .sizeBytes = 4096u, .lastWriteTime = ConflictComparisonContract::kBase};
    facts.destinationItem = {.available = true, .sizeKnown = true, .sizeBytes = 1024u, .lastWriteTime = ConflictComparisonContract::kBase};
    const auto relate     = [&](const ConflictDateRelation date, const ConflictSizeRelation size) noexcept
    {
        facts.dateRelation = static_cast<uint8_t>(date);
        facts.sizeRelation = static_cast<uint8_t>(size);
    };
    const std::wstring sizeText = FormatBytesCompact(4096u);

    // Each role names its own relation; the existing item's words are the inverse of the incoming item's.
    relate(ConflictDateRelation::Newer, ConflictSizeRelation::Larger);
    const std::wstring incoming = FileOperations::BuildConflictPromptItemText(facts, false);
    const std::wstring existing = FileOperations::BuildConflictPromptItemText(facts, true);
    const bool roles = has(incoming, sizeText) && has(incoming, newer) && has(incoming, larger) && ! has(incoming, older) && ! has(incoming, smaller) &&
                       has(existing, older) && has(existing, smaller) && ! has(existing, newer) && ! has(existing, larger) &&
                       FileOperations::BuildConflictPromptFactText(facts).empty();

    auto exactFacts = facts;
    exactFacts.sourceItem.lastWriteTime += 37ll * ConflictComparisonContract::kSecond;
    const auto ticks = static_cast<uint64_t>(exactFacts.sourceItem.lastWriteTime);
    const FILETIME utcFileTime{static_cast<DWORD>(ticks), static_cast<DWORD>(ticks >> 32u)};
    SYSTEMTIME utc{};
    SYSTEMTIME local{};
    std::array<wchar_t, 256u> date{};
    std::array<wchar_t, 64u> time{};
    const bool fullDateTime =
        FileTimeToSystemTime(&utcFileTime, &utc) != FALSE && SystemTimeToTzSpecificLocalTime(nullptr, &utc, &local) != FALSE &&
        GetDateFormatEx(LOCALE_NAME_USER_DEFAULT, DATE_LONGDATE, &local, nullptr, date.data(), static_cast<int>(date.size()), nullptr) > 1 &&
        GetTimeFormatEx(LOCALE_NAME_USER_DEFAULT, 0u, &local, nullptr, time.data(), static_cast<int>(time.size())) > 1;
    const std::wstring exactTime     = FormatStringResource(nullptr, IDS_FMT_FILEOPS_CONFLICT_DATE_TIME, date.data(), time.data());
    const auto exactSourceBytes      = FormatStringResource(nullptr, IDS_ITEM_PROPERTIES_SIZE_BYTES_FMT, exactFacts.sourceItem.sizeBytes);
    const auto exactDestinationBytes = FormatStringResource(nullptr, IDS_ITEM_PROPERTIES_SIZE_BYTES_FMT, exactFacts.destinationItem.sizeBytes);
    const std::wstring exactIncoming = FileOperations::BuildConflictPromptItemText(exactFacts, false, FileOperations::ConflictPromptItemDetail::Exact);
    const std::wstring exactExisting = FileOperations::BuildConflictPromptItemText(exactFacts, true, FileOperations::ConflictPromptItemDetail::Exact);
    const bool exactDetails          = fullDateTime && ! exactTime.empty() && ! exactSourceBytes.empty() && ! exactDestinationBytes.empty() &&
                                       has(exactIncoming, exactTime) && has(exactIncoming, exactSourceBytes) && has(exactExisting, exactDestinationBytes) &&
                                       has(exactIncoming, newer) && has(exactIncoming, larger) && has(exactExisting, older) && has(exactExisting, smaller);

    // Same size and date is said once for both items, and never as "identical".
    relate(ConflictDateRelation::Same, ConflictSizeRelation::Same);
    const std::wstring sameIncoming = FileOperations::BuildConflictPromptItemText(facts, false);
    const bool same = FileOperations::BuildConflictPromptFactText(facts) == sameAll && has(sameIncoming, sizeText) && ! has(sameIncoming, sameDay) &&
                      ! has(sameIncoming, sameLen) && ! has(FileOperations::BuildConflictPromptItemText(facts, true), sameLen);

    relate(ConflictDateRelation::OneHourApart, ConflictSizeRelation::Same);
    const bool hour =
        FileOperations::BuildConflictPromptFactText(facts) == oneHour && ! has(FileOperations::BuildConflictPromptItemText(facts, false), sameLen);

    // A partial comparison says only what is known.
    relate(ConflictDateRelation::Same, ConflictSizeRelation::Smaller);
    const std::wstring mixed = FileOperations::BuildConflictPromptItemText(facts, false);
    relate(ConflictDateRelation::Older, ConflictSizeRelation::Unknown);
    const std::wstring partial = FileOperations::BuildConflictPromptItemText(facts, false);
    const bool partials        = has(mixed, sameDay) && has(mixed, smaller) && has(partial, older) && ! has(partial, larger) && ! has(partial, smaller) &&
                                 ! has(partial, sameLen) && FileOperations::BuildConflictPromptFactText(facts).empty();

    // A consent's own facts keep their line, and an unknown item has no line at all.
    relate(ConflictDateRelation::Same, ConflictSizeRelation::Same);
    facts.factItemCountKnown = true;
    facts.factItemCount      = 3u;
    const bool consentKept   = FileOperations::BuildConflictPromptFactText(facts) != sameAll;
    facts.sourceItem         = {};
    const bool unknownItem   = FileOperations::BuildConflictPromptItemText(facts, false).empty() &&
                               FileOperations::BuildConflictPromptItemText(facts, false, FileOperations::ConflictPromptItemDetail::Exact).empty();

    const bool passed = roles && exactDetails && same && hour && partials && consentKept && unknownItem;
    AppendLog(std::format(L"Conflict comparison text: roles={} exactDetails={} same={} hour={} partials={} consentKept={} unknownItem={} passed={}",
                          roles,
                          exactDetails,
                          same,
                          hour,
                          partials,
                          consentKept,
                          unknownItem,
                          passed));
    return passed;
}

// I63 slice B: a Managed Move onto an existing file at a location that opens items but cannot
// identify them is a name collision the user decides, not a refusal. The decision is raised before
// any byte is read and shows both items' facts; Skip keeps both byte streams, Keep both publishes
// beside the existing item and completes the Move, Cancel changes nothing. Replace (I63 B2) publishes
// over the occupant the user was shown through one replacing rename. When that occupant changed after
// the decision was shown nothing is replaced and the decision is raised again on the current occupant;
// when another program keeps the occupant in use the rename is refused and both files stay.
[[nodiscard]] bool RunFileOperationIdentityLessCollisionDecisionSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                         const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                         const std::filesystem::path& testRoot) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    wil::com_ptr<IFileSystemIO> io;
    const auto root = testRoot / L"identity-less-collision-decision";
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup     = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    bool passed            = true;
    unsigned int caseIndex = 0u;
    using Stage            = FileOperations::OwnedStageDisposition;
    struct Variant final
    {
        bool wholeFolder      = false; // the whole destination folder cannot identify items (a share without file IDs), or only the existing item
        Action decision       = Action::Skip;
        bool occupantReadOnly = false;
        bool occupantChanges  = false; // the occupant is rewritten after the decision is shown and before it is answered
        bool occupantInUse    = false; // after the decision is shown, another program opens the occupant and does not share its deletion
        Stage abortOutcome    = Stage::NotApplicable;
    };
    static constexpr std::array kVariants{
        Variant{false, Action::Overwrite, false, true, false, Stage::Retained},
        Variant{false, Action::Overwrite, false, true, false, Stage::Unknown},
        Variant{false, Action::Skip},
        Variant{false, Action::KeepBoth},
        Variant{false, Action::Cancel},
        Variant{false, Action::Overwrite},
        Variant{false, Action::ReplaceReadOnly, true},
        Variant{false, Action::Overwrite, false, true},
        Variant{false, Action::Overwrite, false, false, true},
        Variant{true, Action::Skip},
        Variant{true, Action::KeepBoth},
        Variant{true, Action::Cancel},
        Variant{true, Action::Overwrite},
        Variant{true, Action::ReplaceReadOnly, true},
        Variant{true, Action::Overwrite, false, true},
        Variant{true, Action::Overwrite, false, false, true},
    };
    for (const Variant& variant : kVariants)
    {
        const bool wholeFolder       = variant.wholeFolder;
        const Action decision        = variant.decision;
        const auto caseRoot          = root / std::format(L"case-{}", caseIndex++);
        const auto source            = caseRoot / L"source" / L"harbor.bin";
        const auto destinationFolder = caseRoot / L"destination";
        const auto destination       = destinationFolder / source.filename();
        const std::string sourceBytes(97u, 's');
        const std::string destinationBytes(131u, 'd');
        const std::string changedBytes(177u, 'x');
        if (! RecreateEmptyDirectory(source.parent_path()) || ! RecreateEmptyDirectory(destinationFolder) || ! WriteFileTextFsIo(io, source, sourceBytes) ||
            ! WriteFileTextFsIo(io, destination, destinationBytes))
            return false;
        if (variant.occupantReadOnly && SetFileAttributesW(destination.c_str(), FILE_ATTRIBUTE_READONLY) == FALSE)
            return false;
        // A refused replacement must not leave a read-only fixture behind for the root cleanup.
        const auto writableCleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SetFileAttributesW(destination.c_str(), FILE_ATTRIBUTE_NORMAL)); });
        // Opened by the responder once the decision is shown: an occupant already in use when the
        // question is built is not offered for replacement at all, as on a location with identity.
        wil::unique_hfile inUse;
        const auto injectionPath = wholeFolder ? destinationFolder : destination;
        RedSalamander::TestSupport::ScopedEnvironmentVariable identitySupport(kSelfTestEnvBindIdentityUnsupportedPath, injectionPath.native());
        FileOperations::QualifiedEndpoint endpoint{
            .pluginId               = L"builtin/file-system",
            .instanceId             = L"host/default",
            .profileId              = L"local",
            .rootId                 = L"local-test-volume",
            .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
            .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
        };
        // The Local destination proves what it published; the decision route requires that proof.
        endpoint.verificationHostReadback = true;
        FileOperations::TransferPlan transfer{};
        transfer.intent                         = FileOperations::TransferIntent::Move;
        transfer.strategy                       = FileOperations::OperationStrategy::Managed;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.selectedItems                  = {{.providerPath = source.native()}};
        transfer.destination.providerFolderPath = destinationFolder.native();
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        const bool abortFails = variant.abortOutcome != Stage::NotApplicable;
        if (abortFails)
        {
            task._debugStageAbortReply = State::Task::DebugStageAbortReply{
                E_ACCESSDENIED, {sizeof(FileSystemConditionalMutationResult), FALSE, TRUE, variant.abortOutcome == Stage::Retained ? TRUE : FALSE}};
        }
        task._operation                = FILESYSTEM_MOVE;
        task._executionMode            = State::ExecutionMode::PerItem;
        task._fileSystem               = localFileSystem;
        task._sourcePaths              = {source};
        task._sourcePluginId           = endpoint.pluginId;
        task._sourcePluginShortId      = L"file";
        task._sourceInstanceContext    = endpoint.instanceId;
        task._sourcePathAttributesHint = {GetFileAttributesW(source.c_str())};
        task._perItemMaxConcurrency    = 1u;
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationFolder,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;

        // The executor blocks on its decision: answer it from a second thread. A prompt that does not
        // offer the planned decision is answered with Cancel so the case cannot hang. A decision raised
        // again (changed occupant) or a refusal raised to the user (occupant in use) is answered Skip.
        std::mutex seenMutex;
        std::optional<State::Task::ConflictPromptState> seenPrompt;
        std::atomic<unsigned int> answered{0u};
        std::atomic<bool> decisionOffered{true};
        std::atomic<bool> followUpAnswerOffered{true};
        std::atomic<bool> occupantChanged{false};
        std::atomic<unsigned int> followUpPrompts{0u};
        std::atomic<uint64_t> followUpDestinationSize{0u};
        HRESULT executeHr = E_PENDING;
        {
            const std::jthread responder([&](const std::stop_token stop) noexcept
            {
                uint64_t answeredGeneration = 0u;
                while (! stop.stop_requested())
                {
                    if (const auto prompt = TryGetConflictPromptCopy(&task); prompt.has_value() && prompt->generation != answeredGeneration)
                    {
                        const bool followUp   = answered.load(std::memory_order_acquire) != 0u;
                        const Action wanted   = followUp && (variant.occupantChanges || variant.occupantInUse) ? Action::Skip : decision;
                        const auto offeredEnd = prompt->actions.begin() + static_cast<std::ptrdiff_t>(prompt->actionCount);
                        const bool offered    = std::find(prompt->actions.begin(), offeredEnd, wanted) != offeredEnd;
                        if (followUp)
                        {
                            followUpPrompts.fetch_add(1u, std::memory_order_acq_rel);
                            followUpDestinationSize.store(prompt->destinationMetadata.sizeKnown ? prompt->destinationMetadata.sizeBytes : 0u,
                                                          std::memory_order_release);
                        }
                        {
                            const std::scoped_lock lock(seenMutex);
                            if (! seenPrompt.has_value())
                                seenPrompt = prompt;
                        }
                        if (! offered)
                            (followUp ? followUpAnswerOffered : decisionOffered).store(false, std::memory_order_release);
                        if (variant.occupantInUse && ! followUp && ! inUse)
                        {
                            inUse.reset(CreateFileW(
                                destination.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
                        }
                        if (variant.occupantChanges && ! followUp && ! occupantChanged.load(std::memory_order_acquire))
                        {
                            // Another writer replaces the occupant's content while the user reads the question.
                            const wil::unique_hfile changed(
                                CreateFileW(destination.c_str(), GENERIC_WRITE, 0u, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr));
                            DWORD written = 0u;
                            occupantChanged.store(
                                changed && WriteFile(changed.get(), changedBytes.data(), static_cast<DWORD>(changedBytes.size()), &written, nullptr) != FALSE &&
                                    written == changedBytes.size(),
                                std::memory_order_release);
                        }
                        if (task.SubmitConflictDecision(prompt->generation, offered ? wanted : Action::Cancel, false))
                        {
                            answeredGeneration = prompt->generation;
                            answered.fetch_add(1u, std::memory_order_acq_rel);
                        }
                    }
                    Sleep(2);
                }
            });
            executeHr = task.ExecuteOperation();
        }
        const bool occupantHeld = inUse.is_valid();
        inUse.reset();
        const HRESULT finalHr = task.FinalizeTypedItemResults(executeHr);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);

        std::string actualSource;
        std::string actualDestination;
        std::error_code error;
        const bool sourceKept             = ReadFileTextFsIo(io, source, actualSource) && actualSource == sourceBytes;
        const bool sourceGone             = ! std::filesystem::exists(source, error) && ! error;
        const bool destinationRead        = ReadFileTextFsIo(io, destination, actualDestination);
        const bool destinationPreserved   = destinationRead && actualDestination == destinationBytes;
        const bool destinationReplaced    = destinationRead && actualDestination == sourceBytes;
        const bool destinationChanged     = destinationRead && actualDestination == changedBytes;
        const DWORD destinationAttributes = GetFileAttributesW(destination.c_str());
        const bool destinationWritable    = destinationAttributes != INVALID_FILE_ATTRIBUTES && (destinationAttributes & FILE_ATTRIBUTE_READONLY) == 0u;
        // Keep both publishes the source's bytes under a new name beside the existing item.
        size_t destinationEntries = 0u;
        size_t keptBothEntries    = 0u;
        size_t leftoverEntries    = 0u;
        bool stageBytesMatch      = false;
        std::wstring stageLeaf;
        for (std::filesystem::directory_iterator it(destinationFolder, error), end; ! error && it != end; it.increment(error))
        {
            ++destinationEntries;
            const std::wstring leaf = it->path().filename().native();
            if (FileOperationArtifacts::HasPossibleArtifactName(leaf))
            {
                ++leftoverEntries;
                std::string staged;
                stageBytesMatch = ReadFileTextFsIo(io, it->path(), staged) && staged == sourceBytes;
                stageLeaf       = leaf;
                continue;
            }
            std::string bytes;
            if (leaf != destination.filename().native() && ReadFileTextFsIo(io, it->path(), bytes) && bytes == sourceBytes)
                ++keptBothEntries;
        }

        const auto shown = [&]() noexcept
        {
            const std::scoped_lock lock(seenMutex);
            return seenPrompt;
        }();
        const auto offers = [&](const Action action) noexcept
        {
            if (! shown.has_value())
                return false;
            const auto offeredEnd = shown->actions.begin() + static_cast<std::ptrdiff_t>(shown->actionCount);
            return std::find(shown->actions.begin(), offeredEnd, action) != offeredEnd;
        };
        // Both items' facts are on the decision. Replace is offered because the Local provider can
        // publish over the occupant the user is shown; a read-only occupant needs its own grant, and a
        // link is never replaced this way.
        const bool promptFacts =
            shown.has_value() && shown->sourceMetadata.available && shown->sourceMetadata.sizeKnown && shown->sourceMetadata.sizeBytes == sourceBytes.size() &&
            shown->sourceMetadata.lastWriteTime != 0 && shown->destinationMetadata.available && shown->destinationMetadata.sizeKnown &&
            shown->destinationMetadata.sizeBytes == destinationBytes.size() && shown->destinationMetadata.lastWriteTime != 0 &&
            shown->comparison.size == FileOperations::ConflictSizeRelation::Smaller && shown->comparison.date != FileOperations::ConflictDateRelation::Unknown;
        // Delete source (I63 B4) is offered here as well: the location cannot say by identity that the two
        // files differ, so the same-file probe answers.
        const bool discardOffered = offers(Action::DiscardSource);
        const bool promptActions =
            discardOffered && (variant.occupantReadOnly ? shown->bucket == State::Task::ConflictBucket::ReadOnlyRegularFileExists &&
                                                              offers(Action::ReplaceReadOnly) && offers(Action::KeepBoth) && offers(Action::Skip) &&
                                                              offers(Action::Cancel) && ! offers(Action::Overwrite) && ! offers(Action::ReplaceLink)
                                                        : offers(Action::KeepBoth) && offers(Action::Skip) && offers(Action::Cancel) &&
                                                              offers(Action::Overwrite) && ! offers(Action::ReplaceReadOnly) && ! offers(Action::ReplaceLink));
        // One decision per collision. A changed occupant raises exactly one more, on the occupant that
        // is there now; a refused rename raises the refusal once, with Skip offered.
        const unsigned int answeredCount = answered.load(std::memory_order_acquire);
        const unsigned int followUpCount = followUpPrompts.load(std::memory_order_acquire);
        const bool onePrompt =
            decisionOffered.load(std::memory_order_acquire) &&
            (abortFails                ? answeredCount == 1u && task._perf.conflictPromptCount == 1u && followUpCount == 0u
             : variant.occupantChanges ? answeredCount == 2u && task._perf.conflictPromptCount == 2u && followUpAnswerOffered.load(std::memory_order_acquire) &&
                                             followUpDestinationSize.load(std::memory_order_acquire) == changedBytes.size()
             : variant.occupantInUse   ? answeredCount == 2u && occupantHeld && followUpAnswerOffered.load(std::memory_order_acquire)
                                       : answeredCount == 1u && task._perf.conflictPromptCount == 1u);

        bool outcome = false;
        if (abortFails)
        {
            const auto& item = task._sourceItemResultBuilders.front().terminal;
            std::vector<State::TaskDiagnosticEntry> diagnostics;
            fileOperations.CollectDiagnostics(diagnostics);
            const auto problems = std::ranges::count_if(diagnostics,
                                                        [&](const auto& entry) noexcept
            {
                const auto* reportedLeaf = std::get_if<std::wstring>(&entry.userText.argument);
                return entry.taskId == task._taskId && entry.userText.messageId == IDS_FMT_FILEOPS_DIAG_STAGE_CLEANUP_UNCONFIRMED &&
                       entry.category == (variant.abortOutcome == Stage::Retained ? L"bridge.stage.abortFailed" : L"bridge.stage.abortUnknown") &&
                       entry.sourcePath == source.native() && entry.destinationPath == destination.native() && reportedLeaf && *reportedLeaf == stageLeaf;
            });
            outcome = problems == 1 && occupantChanged.load(std::memory_order_acquire) && sourceKept && destinationChanged && destinationEntries == 2u &&
                      stageBytesMatch && summary.publishedItemCount == 0u && summary.removedSourceCount == 0u && summary.retainedSourceCount == 1u &&
                      ! summary.quietUserChoice && finalHr == HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE) && item &&
                      item->completion == FileOperations::ItemCompletion::Indeterminate &&
                      item->publication == FileOperations::PublicationState::NotPublished &&
                      item->sourceDisposition == FileOperations::SourceDisposition::Retained && item->ownedStageDisposition == variant.abortOutcome &&
                      task._perf.bridgeStageCreateCount == 1u && task._perf.bridgeStageRetainedCount == 1u;
        }
        else if (decision == Action::Skip)
        {
            outcome = sourceKept && destinationPreserved && destinationEntries == 1u && summary.publishedItemCount == 0u && summary.removedSourceCount == 0u &&
                      summary.retainedSourceCount == 1u && summary.unknownSourceCount == 0u && executeHr != HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        }
        else if (decision == Action::KeepBoth)
        {
            outcome = sourceGone && destinationPreserved && destinationEntries == 2u && keptBothEntries == 1u && summary.publishedItemCount == 1u &&
                      summary.removedSourceCount == 1u && summary.retainedSourceCount == 0u && summary.unknownSourceCount == 0u && SUCCEEDED(finalHr);
        }
        else if (decision == Action::Cancel)
        {
            outcome = sourceKept && destinationPreserved && destinationEntries == 1u && summary.publishedItemCount == 0u && summary.removedSourceCount == 0u &&
                      executeHr == HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }
        else if (variant.occupantChanges)
        {
            // The occupant is no longer the one the user decided on: nothing is replaced, and the
            // decision raised again (answered Skip) leaves the other writer's content and the source.
            outcome = occupantChanged.load(std::memory_order_acquire) && sourceKept && destinationChanged && destinationEntries == 1u &&
                      summary.publishedItemCount == 0u && summary.removedSourceCount == 0u && summary.retainedSourceCount == 1u &&
                      summary.unknownSourceCount == 0u;
        }
        else if (variant.occupantInUse)
        {
            // The replacing rename is refused: the occupant and the source are untouched, the stage is
            // removed, and nothing is written over the occupant instead.
            outcome = sourceKept && destinationPreserved && destinationEntries == 1u && summary.publishedItemCount == 0u && summary.removedSourceCount == 0u &&
                      summary.unknownSourceCount == 0u;
        }
        else
        {
            // Replace and Replace read-only: the occupant now holds the source's bytes and the Move completed.
            outcome = sourceGone && destinationReplaced && destinationWritable && destinationEntries == 1u && summary.publishedItemCount == 1u &&
                      summary.removedSourceCount == 1u && summary.retainedSourceCount == 0u && summary.unknownSourceCount == 0u && SUCCEEDED(finalHr);
        }
        const bool matches = onePrompt && promptFacts && promptActions && outcome && ! error && leftoverEntries == (abortFails ? 1u : 0u);
        AppendLog(std::format(
            L"Identity-less collision decision: wholeFolder={} decision={} abort={} readOnly={} changes={} inUse={} execute=0x{:08X} final=0x{:08X} "
            L"prompts={} answered={} followUps={} followUpOffered={} offered={} facts={} actions={} discard={} sourceKept={} sourceGone={} "
            L"destinationPreserved={} "
            L"replaced={} changed={} "
            L"entries={} keptBoth={} leftovers={} published={} removed={} retained={} unknown={} passed={}",
            wholeFolder,
            static_cast<unsigned int>(decision),
            static_cast<unsigned int>(variant.abortOutcome),
            variant.occupantReadOnly,
            variant.occupantChanges,
            variant.occupantInUse,
            static_cast<unsigned long>(executeHr),
            static_cast<unsigned long>(finalHr),
            static_cast<uint64_t>(task._perf.conflictPromptCount),
            answeredCount,
            followUpCount,
            followUpAnswerOffered.load(std::memory_order_acquire),
            decisionOffered.load(std::memory_order_acquire),
            promptFacts,
            promptActions,
            discardOffered,
            sourceKept,
            sourceGone,
            destinationPreserved,
            destinationReplaced,
            destinationChanged,
            destinationEntries,
            keptBothEntries,
            leftoverEntries,
            summary.publishedItemCount,
            summary.removedSourceCount,
            summary.retainedSourceCount,
            summary.unknownSourceCount,
            matches));
        passed = matches && passed;
    }
    return passed;
}

// I63 B4: Delete source. A Managed Move of one file onto an existing file at an ordinary destination (a location
// that identifies its items). The user answers Delete source. The destination keeps its
// bytes, nothing is copied or staged, the source goes to the Recycle Bin, and the item is reported as already there
// with its source removed, not as skipped. The Local provider's Recycle
// route is the real one; the runner purges the Recycle Bin items it journals for
// originals inside the marked test sandbox.
[[nodiscard]] bool RunFileOperationDiscardSourceSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                         const wil::com_ptr<IFileSystem>& localFileSystem,
                                                         const std::filesystem::path& testRoot) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    wil::com_ptr<IFileSystemIO> io;
    const auto root = testRoot / L"discard-source-decision";
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup     = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const auto longSource  = root / L"Long source leaf for the 8dot3 alias control.bin";
    const auto aliasTarget = root / L"alias-target" / longSource.filename();
    if (! RecreateEmptyDirectory(aliasTarget.parent_path()) || ! WriteFileTextFsIo(io, longSource, "source") ||
        ! WriteFileTextFsIo(io, aliasTarget, "destination") || ! DebugFileOpsMoveCollisionNamesMatchForSelfTest(longSource.native(), aliasTarget.native()))
        return false;

    const auto shortAlias = [](const std::filesystem::path& path, std::wstring_view side) noexcept -> std::wstring
    {
        const auto extended       = MakeExtendedPathForSelfTest(path);
        const DWORD aliasCapacity = GetShortPathNameW(extended.c_str(), nullptr, 0u);
        std::wstring alias(aliasCapacity, L'\0');
        const DWORD aliasLength = aliasCapacity != 0u ? GetShortPathNameW(extended.c_str(), alias.data(), aliasCapacity) : 0u;
        if (aliasLength != 0u && aliasLength < aliasCapacity)
        {
            alias.resize(aliasLength);
            if (! NavigationLocation::EqualsNoCase(std::filesystem::path(alias).filename().native(), path.filename().native()))
                return alias;
        }
        AppendLog(std::format(L"The test volume did not return an alternate 8.3 leaf for the Move collision {}.", side));
        return {};
    };
    const auto sourceAlias      = shortAlias(longSource, L"source");
    const auto destinationAlias = shortAlias(aliasTarget, L"destination");
    std::string aliasBytes;
    if (! sourceAlias.empty())
    {
        const auto unrelatedTarget = root / L"alias-literal-target" / std::filesystem::path(sourceAlias).filename();
        if (! RecreateEmptyDirectory(unrelatedTarget.parent_path()) || ! WriteFileTextFsIo(io, unrelatedTarget, "distinct short-name occupant") ||
            ! ReadFileTextFsIo(io, std::filesystem::path(sourceAlias), aliasBytes) || aliasBytes != "source" ||
            DebugFileOpsMoveCollisionNamesMatchForSelfTest(sourceAlias, unrelatedTarget.native()) ||
            DebugFileOpsMoveCollisionNamesMatchForSelfTest(sourceAlias, aliasTarget.native()))
            return false;
    }
    if (! destinationAlias.empty() && (! ReadFileTextFsIo(io, std::filesystem::path(destinationAlias), aliasBytes) || aliasBytes != "destination" ||
                                       DebugFileOpsMoveCollisionNamesMatchForSelfTest(longSource.native(), destinationAlias) ||
                                       (! sourceAlias.empty() && DebugFileOpsMoveCollisionNamesMatchForSelfTest(sourceAlias, destinationAlias))))
        return false;

    if (! destinationAlias.empty())
    {
        // A short spelling can be created by an earlier publication in this very task.
        // Admission compared the two requested names before that alias existed.
        const auto shortTarget = aliasTarget.parent_path() / std::filesystem::path(destinationAlias).filename();
        State::Task task(fileOperations);
        task._operation      = FILESYSTEM_MOVE;
        task._fileSystem     = localFileSystem;
        task._sourcePluginId = L"builtin/file-system";
        task._sourcePaths    = {longSource, root / L"other.bin"};
        task.InitializeAdmissionInputs(
            std::make_shared<const FileOperations::FileOperationPlanGroup>(),
            {.folder = aliasTarget.parent_path(), .pluginId = L"builtin/file-system", .pluginShortId = L"file", .instanceContext = L"host/default"});
        State::MutationInterlockScopes scopes;
        for (const auto& target : {aliasTarget, shortTarget})
        {
            auto& scope                 = scopes.emplace_back();
            scope.access                = FileOperations::MutationInterlockAccess::PublishDestination;
            scope.endpoint.pluginId     = task._sourcePluginId;
            scope.endpoint.pathIdentity = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem();
            scope.providerPath          = target.native();
        }
        task.InstallPreparedMutationInterlockScopes(std::move(scopes), false);
        if (! DebugFileOpsPublishedAliasForSelfTest(task, longSource.native(), shortTarget.native()))
            return false;
        task.NoteLiveOutputPublished(aliasTarget.native());
        if (! DebugFileOpsPublishedAliasForSelfTest(task, longSource.native(), shortTarget.native()) || ! ReadFileTextFsIo(io, shortTarget, aliasBytes) ||
            aliasBytes != "destination" || ! ReadFileTextFsIo(io, longSource, aliasBytes) || aliasBytes != "source")
            return false;
        AppendLog(L"An earlier Move output is protected at its DOS alias before and after the publication receipt.");
    }

    const auto caseOnlySource = root / L"Case-Rule.bin";
    const auto exactSource    = root / L"case-rule-source" / L"case-rule.bin";
    if (! RecreateEmptyDirectory(exactSource.parent_path()) || ! WriteFileTextFsIo(io, caseOnlySource, "case-only source") ||
        ! WriteFileTextFsIo(io, exactSource, "exact-name source"))
        return false;

    const auto caseModeUnsupported = [](std::wstring_view operation, bool sensitive, DWORD error) noexcept
    {
        const bool unsupported = error == ERROR_INVALID_FUNCTION || error == ERROR_NOT_SUPPORTED || error == ERROR_INVALID_LEVEL;
        AppendLog(std::format(
            L"Move collision case-sensitive={} control {} during {} (Win32 {}).", sensitive, unsupported ? L"unavailable" : L"failed", operation, error));
        return unsupported;
    };
    // Inherited Modify can omit FILE_DELETE_CHILD, which changing case mode needs.
    // Grant only the owner control over the two new fixtures. Never edit a parent's ACL.
    PSECURITY_DESCRIPTOR caseDescriptor = nullptr;
    if (! ConvertStringSecurityDescriptorToSecurityDescriptorW(L"D:P(A;OICI;FA;;;OW)", SDDL_REVISION_1, &caseDescriptor, nullptr))
        return false;
    const wil::unique_hlocal_ptr<void> ownerOnly(caseDescriptor);
    SECURITY_ATTRIBUTES security{sizeof(SECURITY_ATTRIBUTES), ownerOnly.get(), FALSE};
    for (const bool sensitive : {false, true})
    {
        const auto caseTarget = root / (sensitive ? L"case-sensitive-target" : L"case-insensitive-target");
        std::error_code pathError;
        if (! Common::Testing::IsAuthorizedTestSandboxPath(caseTarget, {}, false, pathError) ||
            ! CreateDirectoryW(MakeExtendedPathForSelfTest(caseTarget).c_str(), &security))
        {
            AppendLog(L"Move collision case-control destination fixture could not be created.");
            return false;
        }
        wil::unique_hfile directory(CreateFileW(MakeExtendedPathForSelfTest(caseTarget).c_str(),
                                                FILE_READ_ATTRIBUTES | FILE_WRITE_ATTRIBUTES | FILE_ADD_FILE | FILE_ADD_SUBDIRECTORY | FILE_DELETE_CHILD,
                                                FILE_SHARE_READ | FILE_SHARE_WRITE,
                                                nullptr,
                                                OPEN_EXISTING,
                                                FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT,
                                                nullptr));
        if (! directory)
        {
            AppendLog(std::format(L"Move collision case-control directory could not be opened (Win32 {}).", GetLastError()));
            return false;
        }

        FILE_CASE_SENSITIVE_INFO observed{};
        if (! GetFileInformationByHandleEx(directory.get(), FileCaseSensitiveInfo, &observed, sizeof(observed)))
        {
            if (caseModeUnsupported(L"reading the directory mode", sensitive, GetLastError()))
                continue;
            return false;
        }
        const ULONG expectedFlags = sensitive ? FILE_CS_FLAG_CASE_SENSITIVE_DIR : 0u;
        if ((observed.Flags & FILE_CS_FLAG_CASE_SENSITIVE_DIR) != expectedFlags)
        {
            FILE_CASE_SENSITIVE_INFO desired{.Flags = expectedFlags};
            if (! SetFileInformationByHandle(directory.get(), FileCaseSensitiveInfo, &desired, sizeof(desired)))
            {
                if (caseModeUnsupported(L"setting the directory mode", sensitive, GetLastError()))
                    continue;
                return false;
            }
            if (! GetFileInformationByHandleEx(directory.get(), FileCaseSensitiveInfo, &observed, sizeof(observed)))
            {
                AppendLog(std::format(L"Move collision case-control mode could not be verified (Win32 {}).", GetLastError()));
                return false;
            }
        }
        if ((observed.Flags & FILE_CS_FLAG_CASE_SENSITIVE_DIR) != expectedFlags)
        {
            AppendLog(std::format(L"Move collision case-control expected case-sensitive={} but observed flags 0x{:08X}.", sensitive, observed.Flags));
            return false;
        }
        directory.reset();

        const auto destination     = caseTarget / exactSource.filename();
        const bool expectCaseMatch = ! sensitive;
        if (! WriteFileTextFsIo(io, destination, "existing destination"))
        {
            AppendLog(L"Move collision case-control destination file could not be created.");
            return false;
        }
        const bool exactNameMatches = DebugFileOpsMoveCollisionNamesMatchForSelfTest(exactSource.native(), destination.native());
        const bool caseOnlyMatches  = DebugFileOpsMoveCollisionNamesMatchForSelfTest(caseOnlySource.native(), destination.native());
        if (! exactNameMatches || caseOnlyMatches != expectCaseMatch)
        {
            AppendLog(std::format(L"Move collision name controls failed for case-sensitive={}: exact matched={}, case-only matched={}.",
                                  sensitive,
                                  exactNameMatches,
                                  caseOnlyMatches));
            return false;
        }
        AppendLog(std::format(L"Move collision name controls passed for case-sensitive={}.", sensitive));
    }

    struct Variant final
    {
        bool sameSizeAndDate  = false; // the destination has the source's size and last-write time, or another size
        bool applyToAll       = false; // the answer ticks Apply to all
        bool recycleDestroyed = false;
        bool swapDestination  = false;
    };
    static constexpr std::array kVariants{Variant{true, false, false},
                                          Variant{false, false, false},
                                          Variant{true, true, false},
                                          Variant{false, true, false},
                                          Variant{false, false, true},
                                          Variant{.sameSizeAndDate = true, .applyToAll = true, .swapDestination = true}};
    bool passed            = true;
    unsigned int caseIndex = 0u;
    for (const Variant& variant : kVariants)
    {
        const auto caseRoot          = root / std::format(L"case-{}", caseIndex++);
        const auto source            = caseRoot / L"source" / L"harbor.bin";
        const auto destinationFolder = caseRoot / L"destination";
        const auto destination       = destinationFolder / source.filename();
        const std::string sourceBytes(97u, 's');
        const std::string destinationBytes(variant.sameSizeAndDate ? 97u : 131u, 'd');
        const auto previousDestination = caseRoot / L"original-destination.bin";
        const std::string replacementBytes(destinationBytes.size(), 'r');
        std::error_code error;
        if (! RecreateEmptyDirectory(source.parent_path()) || ! RecreateEmptyDirectory(destinationFolder) || ! WriteFileTextFsIo(io, source, sourceBytes) ||
            ! WriteFileTextFsIo(io, destination, destinationBytes))
            return false;
        const RedSalamander::TestSupport::ScopedEnvironmentVariable destroyedSource(
            kSourceOnlyMoveRecycleDestroyPath, variant.recycleDestroyed ? std::optional<std::wstring_view>(source.native()) : std::nullopt);
        if (variant.sameSizeAndDate)
        {
            // The destination gets the source's last-write time, so the two files are the same size and date.
            const auto sourceTime = std::filesystem::last_write_time(source, error);
            if (error)
                return false;
            std::filesystem::last_write_time(destination, sourceTime, error);
            if (error)
                return false;
        }
        FileOperations::QualifiedEndpoint endpoint{
            .pluginId               = L"builtin/file-system",
            .instanceId             = L"host/default",
            .profileId              = L"local",
            .rootId                 = L"local-test-volume",
            .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
            .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
        };
        endpoint.verificationHostReadback = true;
        FileOperations::TransferPlan transfer{};
        transfer.intent                         = FileOperations::TransferIntent::Move;
        transfer.strategy                       = FileOperations::OperationStrategy::Managed;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.selectedItems                  = {{.providerPath = source.native()}};
        transfer.destination.providerFolderPath = destinationFolder.native();
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        if (variant.recycleDestroyed)
            task._taskId = 0xD357202612160001ull;
        else if (variant.swapDestination)
            task._taskId = 0xD357202612160002ull;
        task._operation                = FILESYSTEM_MOVE;
        task._executionMode            = State::ExecutionMode::PerItem;
        task._fileSystem               = localFileSystem;
        task._sourcePaths              = {source};
        task._sourcePluginId           = endpoint.pluginId;
        task._sourcePluginShortId      = L"file";
        task._sourceInstanceContext    = endpoint.instanceId;
        task._sourcePathAttributesHint = {GetFileAttributesW(source.c_str())};
        task._perItemMaxConcurrency    = 1u;
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationFolder,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;

        // The executor blocks on its decision: answer it from a second thread. A prompt that does not offer
        // Delete source is answered Cancel so the case cannot hang.
        std::mutex seenMutex;
        std::optional<State::Task::ConflictPromptState> seenPrompt;
        std::atomic<unsigned int> answered{0u};
        std::atomic<bool> decisionOffered{true};
        HRESULT executeHr = E_PENDING;
        {
            const std::jthread responder([&](const std::stop_token stop) noexcept
            {
                uint64_t answeredGeneration = 0u;
                while (! stop.stop_requested())
                {
                    if (const auto prompt = TryGetConflictPromptCopy(&task); prompt.has_value() && prompt->generation != answeredGeneration)
                    {
                        const auto offeredEnd = prompt->actions.begin() + static_cast<std::ptrdiff_t>(prompt->actionCount);
                        const bool offered    = std::find(prompt->actions.begin(), offeredEnd, Action::DiscardSource) != offeredEnd;
                        {
                            const std::scoped_lock lock(seenMutex);
                            if (! seenPrompt.has_value())
                                seenPrompt = prompt;
                        }
                        if (! offered)
                            decisionOffered.store(false, std::memory_order_release);
                        bool accept = offered && answeredGeneration == 0u;
                        if (accept && variant.swapDestination)
                        {
                            // Change only the occupant, preserving the displayed size and date.
                            std::error_code fileError;
                            const auto time = std::filesystem::last_write_time(destination, fileError);
                            accept          = ! fileError && MoveFileW(destination.c_str(), previousDestination.c_str()) &&
                                              SelfTest::WriteTextFile(destination, replacementBytes);
                            if (accept)
                            {
                                std::filesystem::last_write_time(destination, time, fileError);
                                accept = ! fileError;
                            }
                        }
                        if (task.SubmitConflictDecision(prompt->generation, accept ? Action::DiscardSource : Action::Cancel, variant.applyToAll))
                        {
                            answeredGeneration = prompt->generation;
                            answered.fetch_add(1u, std::memory_order_acq_rel);
                        }
                    }
                    Sleep(2);
                }
            });
            executeHr = task.ExecuteOperation();
        }
        const HRESULT finalHr = task.FinalizeTypedItemResults(executeHr);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);

        std::string actualDestination;
        const bool sourceGone           = ! std::filesystem::exists(source, error) && ! error;
        const bool destinationPreserved = ReadFileTextFsIo(io, destination, actualDestination) && actualDestination == destinationBytes;
        size_t destinationEntries       = 0u;
        for (std::filesystem::directory_iterator it(destinationFolder, error), end; ! error && it != end; it.increment(error))
            ++destinationEntries;

        const auto shown = [&]() noexcept
        {
            const std::scoped_lock lock(seenMutex);
            return seenPrompt;
        }();
        const auto listed = [](const auto& actions, size_t count, const Action action) noexcept
        {
            const auto end = actions.begin() + static_cast<std::ptrdiff_t>(std::min(count, actions.size()));
            return std::find(actions.begin(), end, action) != end;
        };
        const auto hasDirectDiscard = [&]() noexcept
        {
            if (! shown.has_value() || ! listed(shown->actions, shown->actionCount, Action::DiscardSource))
                return false;
            const auto end  = shown->primaryActions.begin() + static_cast<std::ptrdiff_t>(shown->primaryActionCount);
            const auto skip = std::find(shown->primaryActions.begin(), end, Action::Skip);
            return skip != end && skip + 1 != end && skip[1] == Action::DiscardSource &&
                   ! listed(shown->overflowActions, shown->overflowActionCount, Action::DiscardSource);
        };
        const bool promptActions = hasDirectDiscard() && shown->defaultAction == Action::Cancel && shown->escapeAction == Action::Cancel &&
                                   ! listed(shown->actions, shown->actionCount, Action::DiscardSourceMatchingNames) &&
                                   ! listed(shown->actions, shown->actionCount, Action::DiscardSourceSameSizeAndDate);
        const bool promptFacts =
            shown.has_value() && shown->sourceMetadata.available && shown->sourceMetadata.sizeKnown && shown->sourceMetadata.sizeBytes == sourceBytes.size() &&
            shown->destinationMetadata.available && shown->destinationMetadata.sizeKnown && shown->destinationMetadata.sizeBytes == destinationBytes.size() &&
            (variant.sameSizeAndDate
                 ? shown->comparison.date == FileOperations::ConflictDateRelation::Same && shown->comparison.size == FileOperations::ConflictSizeRelation::Same
                 : shown->comparison.size == FileOperations::ConflictSizeRelation::Smaller);
        const bool onePrompt =
            decisionOffered.load(std::memory_order_acquire) && answered.load(std::memory_order_acquire) == 1u && task._perf.conflictPromptCount == 1u;
        // The direct action is one-shot even when the sizes match and Apply to all is checked.
        const size_t cachedDecisions =
            static_cast<size_t>(std::ranges::count_if(task._conflictArbiter.decisionCache, [](const auto& entry) noexcept { return entry.has_value(); }));
        const bool remembered    = cachedDecisions == 0u;
        const bool stableStorage = sourceGone && destinationPreserved && destinationEntries == 1u && summary.publishedItemCount == 0u &&
                                   summary.removedSourceCount == 1u && summary.retainedSourceCount == 0u && summary.unknownSourceCount == 0u &&
                                   summary.skippedItemCount == 0u && ! task._observedSkipAction.load(std::memory_order_acquire);
        bool outcome             = false;
        const auto& builders     = task._sourceItemResultBuilders;
        const auto* item         = builders.size() == 1u && builders.front().terminal ? &builders.front().terminal.value() : nullptr;
        if (variant.swapDestination)
        {
            std::string original;
            std::string previous;
            const HRESULT refused = HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
            outcome = ! sourceGone && ReadFileTextFsIo(io, source, original) && original == sourceBytes &&
                      ReadFileTextFsIo(io, previousDestination, previous) && previous == destinationBytes && actualDestination == replacementBytes && ! error &&
                      destinationEntries == 1u && executeHr == refused && finalHr == refused && item &&
                      item->strategy == FileOperations::OperationStrategy::Managed && item->status == refused &&
                      item->completion == FileOperations::ItemCompletion::Failed && item->publication == FileOperations::PublicationState::NotPublished &&
                      item->sourceDisposition == FileOperations::SourceDisposition::Retained && summary.failedItemCount == 1u &&
                      summary.retainedSourceCount == 1u && summary.unknownSourceCount == 0u && summary.skippedItemCount == 0u &&
                      summary.alreadyThereSourceRemovedCount == 0u && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 0u;
        }
        else if (variant.recycleDestroyed)
        {
            outcome = stableStorage && GetEnvVarTrimmed(kSourceOnlyMoveRecycleDestroyPath).empty() && executeHr == COPYENGINE_E_RECYCLE_FORCE_NUKE &&
                      finalHr == COPYENGINE_E_RECYCLE_FORCE_NUKE && summary.failedItemCount == 1u && summary.alreadyThereSourceRemovedCount == 0u &&
                      task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 0u && item &&
                      item->strategy == FileOperations::OperationStrategy::Managed && item->status == COPYENGINE_E_RECYCLE_FORCE_NUKE &&
                      item->completion == FileOperations::ItemCompletion::Failed && item->publication == FileOperations::PublicationState::NotPublished &&
                      item->sourceDisposition == FileOperations::SourceDisposition::Removed &&
                      HasSourceOnlyMoveDestroyedDiagnostic(fileOperations, task._taskId, source, destination);
        }
        else
        {
            outcome = stableStorage && executeHr == S_OK && finalHr == S_OK && summary.failedItemCount == 0u && summary.alreadyThereSourceRemovedCount == 1u &&
                      summary.resultSummary == LoadStringResource(nullptr, IDS_FILEOPS_RESULT_ALREADY_THERE_SOURCE_REMOVED);
        }
        const bool matches = onePrompt && promptActions && promptFacts && remembered && outcome;
        AppendLog(std::format(
            L"Delete source decision: sameSizeAndDate={} applyToAll={} destroyed={} swap={} execute=0x{:08X} final=0x{:08X} prompts={} answered={} offered={} "
            L"actions={} facts={} remembered={} cached={} sourceGone={} destinationPreserved={} entries={} published={} removed={} "
            L"retained={} unknown={} skipped={} failed={} alreadyThere={} passed={}",
            variant.sameSizeAndDate,
            variant.applyToAll,
            variant.recycleDestroyed,
            variant.swapDestination,
            static_cast<unsigned long>(executeHr),
            static_cast<unsigned long>(finalHr),
            static_cast<uint64_t>(task._perf.conflictPromptCount),
            answered.load(std::memory_order_acquire),
            decisionOffered.load(std::memory_order_acquire),
            promptActions,
            promptFacts,
            remembered,
            cachedDecisions,
            sourceGone,
            destinationPreserved,
            destinationEntries,
            summary.publishedItemCount,
            summary.removedSourceCount,
            summary.retainedSourceCount,
            summary.unknownSourceCount,
            summary.skippedItemCount,
            summary.failedItemCount,
            summary.alreadyThereSourceRemovedCount,
            matches));
        passed = matches && passed;
    }
    return passed;
}

// I63 G7 (D-14): the power API behind the keep-awake request, replaced by a counting fake so the case depends on nothing
// about the machine's power policy. The create function hands out a real event handle (the request owns and closes it).
struct KeepAwakeSelfTestApi final
{
    uint32_t createCalls = 0u;
    uint32_t setCalls    = 0u;
    uint32_t clearCalls  = 0u;
    bool failCreate      = false;
    bool failSet         = false;
    bool failClear       = false;
    HANDLE lastCreated   = nullptr; // borrowed observation only; PowerRequest owns and closes the event

    [[nodiscard]] static wil::unique_handle Create(void* context, wchar_t* reason) noexcept
    {
        auto* const self = static_cast<KeepAwakeSelfTestApi*>(context);
        ++self->createCalls;
        if (self->failCreate || reason == nullptr || *reason == L'\0')
        {
            SetLastError(ERROR_ACCESS_DENIED);
            return {};
        }
        self->lastCreated = CreateEventW(nullptr, TRUE, FALSE, nullptr);
        return wil::unique_handle(self->lastCreated);
    }
    [[nodiscard]] static bool Set(void* context, HANDLE request) noexcept
    {
        auto* const self = static_cast<KeepAwakeSelfTestApi*>(context);
        ++self->setCalls;
        if (self->failSet)
            SetLastError(ERROR_NOT_SUPPORTED);
        return ! self->failSet && request != nullptr;
    }
    [[nodiscard]] static bool Clear(void* context, HANDLE request) noexcept
    {
        auto* const self = static_cast<KeepAwakeSelfTestApi*>(context);
        ++self->clearCalls;
        if (self->failClear)
            SetLastError(ERROR_GEN_FAILURE);
        return ! self->failClear && request != nullptr;
    }
    [[nodiscard]] FileOperations::PowerRequestApi Api() noexcept
    {
        FileOperations::PowerRequestApi api{};
        api.create  = &Create;
        api.set     = &Set;
        api.clear   = &Clear;
        api.context = this;
        return api;
    }
};

// I63 slice F (F1): stable stream rows in the engine, on tasks that are never admitted (no worker, no I/O), as in
// RunFolderFileWorkReducerControls. The byte-report reducer runs with fixed ticks: a stream keeps its slot while a lower
// stream ends and its entry is compacted away or removed, the lowest free slot goes to the next stream, a finished stream
// holds its slot for the 300 ms linger, and a stream that replaced an evicted one takes its slot. The lifecycle reducer:
// a new stream that reuses a finished entry takes the lowest free slot, and a stream that begins its next file keeps its
// slot. What this does not prove: the popup's drawing of the slots (its snapshot copies the field; the rows are drawn
// from it by ResolveVisibleStreamRows).
[[nodiscard]] bool RunFileOperationStreamSlotSelfTest(FolderWindow::FileOperationState& owner) noexcept
{
    using Task                 = FolderWindow::FileOperationState::Task;
    constexpr size_t kNoStream = Task::kMaxInFlightFiles + 1u;

    unsigned int step = 0u;
    const auto fail   = [&step](const wchar_t* what) noexcept
    {
        AppendLog(std::format(L"Stream slot self-test failed at step {}: {}", step, what));
        return false;
    };
    const auto slotOf = [](Task& subject, uint64_t stream) noexcept -> size_t
    {
        std::scoped_lock lock(subject._inFlightFilesMutex);
        for (size_t index = 0u; index < subject._inFlightFileCount; ++index)
            if (subject._inFlightFiles[index].progressStreamId == stream)
                return subject._inFlightFiles[index].streamSlot;
        return kNoStream;
    };
    const auto slotsDistinct = [](Task& subject) noexcept
    {
        std::scoped_lock lock(subject._inFlightFilesMutex);
        uint32_t seen = 0u;
        for (size_t index = 0u; index < subject._inFlightFileCount; ++index)
        {
            const size_t slot = subject._inFlightFiles[index].streamSlot;
            if (slot >= Task::kMaxInFlightFiles || (seen & (uint32_t{1u} << slot)) != 0u)
                return false;
            seen |= uint32_t{1u} << slot;
        }
        return true;
    };

    // Byte reports (UpdateInFlightFileProgress), every file 100 bytes, at fixed ticks.
    {
        Task streams(owner);
        const int cookieAnchor   = 0;
        const void* const cookie = &cookieAnchor;
        const auto report        = [&streams, cookie](uint64_t stream, uint64_t completed, ULONGLONG tick) noexcept
        {
            const std::wstring path = std::format(L"take-{:02}.wav", stream);
            FolderWindowFileOperationsStateInternal::UpdateInFlightFileProgress(streams, cookie, stream, path.c_str(), 100u, completed, tick, false);
        };
        ++step;
        report(1u, 10u, 1'000u);
        report(2u, 10u, 1'000u);
        report(3u, 10u, 1'000u);
        if (slotOf(streams, 1u) != 0u || slotOf(streams, 2u) != 1u || slotOf(streams, 3u) != 2u)
            return fail(L"the first streams take slots 0, 1 and 2");
        ++step;
        report(1u, 100u, 1'100u); // stream 1 completes
        report(2u, 20u, 1'500u);  // its entry expires 300 ms after completion and the array is compacted
        if (slotOf(streams, 1u) != kNoStream || slotOf(streams, 2u) != 1u || slotOf(streams, 3u) != 2u)
            return fail(L"a stream keeps its slot when a lower stream ends");
        ++step;
        report(4u, 10u, 1'500u);
        report(5u, 10u, 1'500u);
        if (slotOf(streams, 4u) != 0u || slotOf(streams, 5u) != 3u)
            return fail(L"the lowest free slot goes to the next stream");
        ++step;
        report(3u, 100u, 1'600u); // stream 3 completes
        report(6u, 10u, 1'700u);  // 100 ms later its finished row still holds slot 2
        if (slotOf(streams, 3u) != 2u || slotOf(streams, 6u) != 4u)
            return fail(L"a finished stream holds its slot for the linger");
        ++step;
        report(7u, 10u, 2'000u); // 400 ms after: stream 3 has expired and slot 2 is free
        if (slotOf(streams, 3u) != kNoStream || slotOf(streams, 7u) != 2u)
            return fail(L"a slot is free after the linger");
        ++step;
        report(2u, 30u, 2'100u);
        report(4u, 20u, 2'100u);
        FolderWindowFileOperationsStateInternal::RemoveInFlightFileBySourcePath(streams, L"take-04.wav");
        if (slotOf(streams, 4u) != kNoStream || slotOf(streams, 2u) != 1u || slotOf(streams, 5u) != 3u || slotOf(streams, 6u) != 4u ||
            slotOf(streams, 7u) != 2u || ! slotsDistinct(streams))
            return fail(L"removing a stream moves no other stream");
        ++step;
        for (uint64_t stream = 10u; stream < 22u; ++stream)
            report(stream, 10u, 2'200u);
        if (slotOf(streams, 10u) != 0u || slotOf(streams, 11u) != 5u || slotOf(streams, 21u) != 15u || ! slotsDistinct(streams))
            return fail(L"sixteen streams take sixteen distinct slots");
        ++step;
        report(30u, 10u, 2'300u); // the array is full: the stream with the oldest report (5, at 1500) is evicted
        if (slotOf(streams, 5u) != kNoStream || slotOf(streams, 30u) != 3u || ! slotsDistinct(streams))
            return fail(L"a stream that replaced an evicted one takes its slot");
    }

    // Lifecycle reports (FileSystemReportFileWork). These read the real tick, so only rules that do not depend on the
    // linger are checked: a reused finished entry is excluded from the slots held, and a stream's own slot is never taken.
    {
        Task lifecycle(owner);
        lifecycle._executionMode = FolderWindow::FileOperationState::ExecutionMode::PerItem;
        lifecycle._fileWorkScopes.resize(1u);
        Task::PerItemCallbackCookie itemCookie(0u);
        FileSystemFileWorkProgress work{};
        work.sizeBytes = sizeof(work);
        work.phase     = FileSystemFileWorkPhase::ScopeSupported;
        ++step;
        if (FAILED(lifecycle.FileSystemReportFileWork(&work, &itemCookie)))
            return fail(L"the scope report was refused");
        const auto send = [&lifecycle, &itemCookie, &work](
                              uint64_t leaf, uint64_t stream, FileSystemFileWorkPhase phase, const wchar_t* destination = L"accepted.flac") noexcept
        {
            const std::wstring path = std::format(L"mix-{:02}.flac", leaf);
            work                    = {};
            work.sizeBytes          = sizeof(work);
            work.phase              = phase;
            work.kind               = FileSystemFileWorkKind::RegularFile;
            work.logicalLeafId      = leaf;
            work.progressStreamId   = stream;
            work.sourcePath         = path.c_str();
            work.sizeKnown          = TRUE;
            work.totalBytes         = 100u;
            work.completedBytes     = phase == FileSystemFileWorkPhase::Begin ? 0u : 100u;
            work.disposition     = phase == FileSystemFileWorkPhase::Terminal ? FileSystemFileWorkDisposition::Completed : FileSystemFileWorkDisposition::None;
            work.status          = S_OK;
            work.destinationPath = destination;
            return SUCCEEDED(lifecycle.FileSystemReportFileWork(&work, &itemCookie));
        };
        ++step;
        if (! send(1u, 0u, FileSystemFileWorkPhase::Begin) || ! send(2u, 1u, FileSystemFileWorkPhase::Begin) || ! send(3u, 2u, FileSystemFileWorkPhase::Begin))
            return fail(L"a lifecycle Begin was refused");
        if (slotOf(lifecycle, 0u) != 0u || slotOf(lifecycle, 1u) != 1u || slotOf(lifecycle, 2u) != 2u)
            return fail(L"lifecycle streams take slots 0, 1 and 2");
        ++step;
        if (! send(1u, 0u, FileSystemFileWorkPhase::Terminal) || ! send(4u, 3u, FileSystemFileWorkPhase::Begin))
            return fail(L"a lifecycle report was refused (reuse)");
        // Stream 3 reuses stream 0's finished entry and takes the lowest slot no other stream holds.
        if (slotOf(lifecycle, 0u) != kNoStream || slotOf(lifecycle, 3u) != 0u || slotOf(lifecycle, 1u) != 1u || slotOf(lifecycle, 2u) != 2u)
            return fail(L"a new stream in a finished entry takes the lowest free slot");
        ++step;
        if (! send(2u, 1u, FileSystemFileWorkPhase::Terminal) || ! send(5u, 1u, FileSystemFileWorkPhase::Begin))
            return fail(L"a lifecycle report was refused (next file)");
        if (slotOf(lifecycle, 1u) != 1u || ! slotsDistinct(lifecycle))
            return fail(L"a stream that begins its next file keeps its slot");

        // A decision, a stale attempt, or even a publication on its own cannot prove an overwrite.
        ++step;
        {
            std::scoped_lock lock(lifecycle._inFlightFilesMutex);
            for (auto& row : lifecycle._inFlightFiles)
                if (row.logicalLeafId == 5u)
                    row.olderReplacementDestination = L"accepted.flac";
        }
        if (! send(5u, 1u, FileSystemFileWorkPhase::ReplacedExpectedFile) || ! send(5u, 1u, FileSystemFileWorkPhase::Published) ||
            ! send(2u, 1u, FileSystemFileWorkPhase::ReplacedExpectedFile) || ! send(5u, 1u, FileSystemFileWorkPhase::ReplacedExpectedFile, L"renamed.flac") ||
            lifecycle._confirmedOlderReplacementCount.load() != 0u || ! send(5u, 1u, FileSystemFileWorkPhase::ReplacedExpectedFile) ||
            ! send(5u, 1u, FileSystemFileWorkPhase::ReplacedExpectedFile) || ! send(5u, 1u, FileSystemFileWorkPhase::Terminal) ||
            ! send(5u, 1u, FileSystemFileWorkPhase::ReplacedExpectedFile) || lifecycle._confirmedOlderReplacementCount.load() != 1u)
            return fail(L"an older file is credited exactly once for a committed replacement on the approved leaf");
    }

    // Both reducers on one array. A finished leaf's linger ends while another stream still copies, a byte report
    // compacts the array, and a third stream begins in the entry the compaction vacated. That entry must hold nothing
    // of its earlier occupant: read as a live leaf this Begin replaces, it would withdraw the task's file counts for good.
    {
        Task compacted(owner);
        compacted._executionMode = FolderWindow::FileOperationState::ExecutionMode::PerItem;
        compacted._fileWorkScopes.resize(1u);
        Task::PerItemCallbackCookie itemCookie(0u);
        FileSystemFileWorkProgress work{};
        work.sizeBytes = sizeof(work);
        work.phase     = FileSystemFileWorkPhase::ScopeSupported;
        ++step;
        if (FAILED(compacted.FileSystemReportFileWork(&work, &itemCookie)))
            return fail(L"the scope report was refused (compaction)");
        const auto send = [&compacted, &itemCookie, &work](uint64_t leaf, uint64_t stream, FileSystemFileWorkPhase phase) noexcept
        {
            const std::wstring path = std::format(L"mix-{:02}.flac", leaf);
            work                    = {};
            work.sizeBytes          = sizeof(work);
            work.phase              = phase;
            work.kind               = FileSystemFileWorkKind::RegularFile;
            work.logicalLeafId      = leaf;
            work.progressStreamId   = stream;
            work.sourcePath         = path.c_str();
            work.sizeKnown          = TRUE;
            work.totalBytes         = 100u;
            work.completedBytes     = phase == FileSystemFileWorkPhase::Begin ? 0u : 100u;
            work.disposition = phase == FileSystemFileWorkPhase::Terminal ? FileSystemFileWorkDisposition::Completed : FileSystemFileWorkDisposition::None;
            work.status      = S_OK;
            return SUCCEEDED(compacted.FileSystemReportFileWork(&work, &itemCookie));
        };
        ++step;
        if (! send(1u, 0u, FileSystemFileWorkPhase::Begin) || ! send(1u, 0u, FileSystemFileWorkPhase::Terminal) ||
            ! send(2u, 1u, FileSystemFileWorkPhase::Begin) || ! compacted._copiedFileCountKnown.load(std::memory_order_acquire))
            return fail(L"a lifecycle report was refused, or the counts were not known (compaction)");
        ++step;
        {
            std::scoped_lock lock(compacted._inFlightFilesMutex);
            compacted._inFlightFiles[0].lastUpdateTick = 1u; // long ago: the finished leaf's linger is over
        }
        FolderWindowFileOperationsStateInternal::UpdateInFlightFileProgress(compacted, &itemCookie, 1u, L"mix-02.flac", 100u, 50u, GetTickCount64(), false);
        {
            std::scoped_lock lock(compacted._inFlightFilesMutex);
            if (compacted._inFlightFileCount != 1u || compacted._inFlightFiles[0].logicalLeafId != 2u || compacted._inFlightFiles[1].explicitLifecycle ||
                ! compacted._inFlightFiles[1].sourcePath.empty())
                return fail(L"the byte report compacts the array and leaves the vacated entry empty");
        }
        ++step;
        if (! send(3u, 2u, FileSystemFileWorkPhase::Begin) || ! compacted._copiedFileCountKnown.load(std::memory_order_acquire))
            return fail(L"a stream that begins in a vacated entry keeps the task's file counts known");
        {
            std::scoped_lock lock(compacted._inFlightFilesMutex);
            if (compacted._inFlightFileCount != 2u || compacted._inFlightFiles[1].logicalLeafId != 3u)
                return fail(L"the new stream took the vacated entry");
        }

        // A provider can number the next public call from one again. After compaction
        // the new leaf uses the same path and ID, first on another worker, then the
        // same worker. Neither terminal bytes nor an earlier size sample may leak.
        ++step;
        if (! send(2u, 1u, FileSystemFileWorkPhase::Terminal) || ! send(3u, 2u, FileSystemFileWorkPhase::Terminal))
            return fail(L"the compacted streams did not finish");
        constexpr uint64_t worker = 4u;
        for (unsigned int attempt = 0u; attempt < 2u; ++attempt)
        {
            ++step;
            work           = {};
            work.sizeBytes = sizeof(work);
            work.phase     = FileSystemFileWorkPhase::ScopeSupported;
            itemCookie.nativeCopyWork.emplace();
            if (FAILED(compacted.FileSystemReportFileWork(&work, &itemCookie)) || ! send(2u, worker, FileSystemFileWorkPhase::Begin))
                return fail(L"same-name stream did not begin in a fresh traversal");
            FolderWindowFileOperationsStateInternal::UpdateInFlightFileProgress(
                compacted, &itemCookie, worker, L"mix-02.flac", 100u, 17u, GetTickCount64(), false);
            {
                std::scoped_lock lock(compacted._inFlightFilesMutex);
                const auto& row = compacted._inFlightFiles[0];
                if (row.terminal || row.progressStreamId != worker || row.logicalLeafId != 2u || row.completedBytes != 17u || row.publicationCounted ||
                    compacted._fileWorkKnownSizeFiles != 1u || compacted._fileWorkKnownSizeBytes != 100u || itemCookie.nativeCopyPendingLeaves != 1u)
                    return fail(L"same name or ID inherited a stale stream or a counted leaf");
            }
            if (! send(2u, worker, FileSystemFileWorkPhase::Terminal) || ! itemCookie.nativeCopyWork || itemCookie.nativeCopyPendingLeaves != 0u)
                return fail(L"the new stream did not settle once");
        }
    }
    return true;
}

// I63 G7 (D-14): keep the computer awake while a task runs. The pure predicate table first, then the process-wide request
// through the fake power API. Real tasks are not driven through these states here: Task::UpdateKeepAwake only reads
// atomics the task already keeps and hands them to the lease, so the lease is driven with synthetic facts for two tasks.
// What this does not prove: that each hook in the task code fires (admission, leaving the operation, pause, queue pause,
// the wait for an answer, cancel, finish).
[[nodiscard]] bool RunFileOperationKeepAwakeSelfTest(FolderWindow::FileOperationState& owner) noexcept
{
    using FileOperations::KeepAwakeFacts;
    using FileOperations::KeepAwakeLease;
    using FileOperations::PowerRequest;
    using FileOperations::TaskNeedsMachineAwake;

    unsigned int step = 0u;
    const auto fail   = [&step](std::wstring_view what) noexcept
    {
        AppendLog(std::format(L"Keep awake self-test failed at step {}: {}", step, what));
        return false;
    };
    const auto facts = [](bool admitted, bool finished, bool stopping, bool userPaused, bool awaitingAnswer) noexcept
    {
        KeepAwakeFacts value{};
        value.admitted       = admitted;
        value.finished       = finished;
        value.stopping       = stopping;
        value.userPaused     = userPaused;
        value.awaitingAnswer = awaitingAnswer;
        return value;
    };

    // The predicate: admitted, finished, stopping, userPaused, awaitingAnswer.
    struct Row final
    {
        KeepAwakeFacts input;
        bool awake;
    };
    const std::array<Row, 12u> rows{{
        {facts(false, false, false, false, false), false}, // only queued
        {facts(true, false, false, false, false), true},   // running
        {facts(true, false, false, true, false), false},   // paused by the user
        {facts(true, false, false, false, true), false},   // waiting for an answer
        {facts(true, false, false, true, true), false},
        {facts(true, false, true, false, false), true},  // stopping
        {facts(true, false, true, true, false), true},   // stopping although it was paused
        {facts(true, false, true, false, true), true},   // stopping although it was waiting
        {facts(true, true, false, false, false), false}, // finished
        {facts(true, true, true, false, false), false},
        {facts(false, false, true, false, false), false}, // a stop request on a task that never started working
        {facts(false, false, false, true, true), false},
    }};
    for (const Row& row : rows)
    {
        ++step;
        if (TaskNeedsMachineAwake(row.input) != row.awake)
            return fail(L"predicate table");
    }
    for (unsigned int mask = 0u; mask < 32u; ++mask)
    {
        ++step;
        const KeepAwakeFacts value = facts((mask & 1u) != 0u, (mask & 2u) != 0u, (mask & 4u) != 0u, (mask & 8u) != 0u, (mask & 16u) != 0u);
        const bool expected        = ! value.admitted || value.finished ? false : value.stopping ? true : ! (value.userPaused || value.awaitingAnswer);
        if (TaskNeedsMachineAwake(value) != expected)
            return fail(L"predicate exhaustive");
    }

    const KeepAwakeFacts queued   = facts(false, false, false, false, false);
    const KeepAwakeFacts running  = facts(true, false, false, false, false);
    const KeepAwakeFacts awaiting = facts(true, false, false, false, true);
    const KeepAwakeFacts paused   = facts(true, false, false, true, false);
    const KeepAwakeFacts stopping = facts(true, false, true, true, false);
    const KeepAwakeFacts finished = facts(true, true, false, false, false);
    const auto apply    = [](KeepAwakeLease& lease, const KeepAwakeFacts& current) noexcept { lease.Update([&current]() noexcept { return current; }); };
    const auto counters = [](const PowerRequest& request, uint32_t holders, uint32_t acquires, uint32_t releases, uint32_t failures, bool held) noexcept
    {
        const PowerRequest::Counters actual = request.GetCounters();
        return actual.holders == holders && actual.acquireTransitions == acquires && actual.releaseTransitions == releases && actual.failures == failures &&
               actual.held == held;
    };

    // Two tasks and one request.
    {
        KeepAwakeSelfTestApi fake;
        PowerRequest request(fake.Api());
        KeepAwakeLease first(request);
        KeepAwakeLease second(request);

        ++step;
        apply(first, queued);
        apply(second, queued);
        if (! counters(request, 0u, 0u, 0u, 0u, false) || fake.createCalls != 0u)
            return fail(L"queued tasks acquire nothing");
        ++step;
        apply(first, running);
        if (! counters(request, 1u, 1u, 0u, 0u, true) || fake.createCalls != 1u || fake.setCalls != 1u)
            return fail(L"the first running task acquires once");
        ++step;
        apply(second, running);
        if (! counters(request, 2u, 1u, 0u, 0u, true) || fake.setCalls != 1u)
            return fail(L"a second running task adds no acquire");
        ++step;
        apply(first, finished);
        apply(first, finished);
        if (! counters(request, 1u, 1u, 0u, 0u, true) || fake.clearCalls != 0u)
            return fail(L"one task ending keeps the request, and Update is idempotent");
        ++step;
        apply(second, awaiting);
        if (! counters(request, 0u, 1u, 1u, 0u, false) || fake.clearCalls != 1u)
            return fail(L"the only task waiting for an answer releases");
        ++step;
        apply(second, running);
        if (! counters(request, 1u, 2u, 1u, 0u, true) || fake.createCalls != 1u || fake.setCalls != 2u)
            return fail(L"the answer acquires again and reuses the handle");
        ++step;
        apply(second, paused);
        if (! counters(request, 0u, 2u, 2u, 0u, false) || fake.clearCalls != 2u)
            return fail(L"a user pause releases");
        ++step;
        apply(second, running);
        if (! counters(request, 1u, 3u, 2u, 0u, true))
            return fail(L"resume acquires");
        ++step;
        apply(second, stopping);
        if (! counters(request, 1u, 3u, 2u, 0u, true))
            return fail(L"stopping while paused keeps the request");
        ++step;
        apply(second, finished);
        if (! counters(request, 0u, 3u, 3u, 0u, false) || fake.clearCalls != 3u)
            return fail(L"the last task ending releases");
        ++step;
        {
            KeepAwakeLease scoped(request);
            apply(scoped, running);
            if (! counters(request, 1u, 4u, 3u, 0u, true) || ! scoped.Held())
                return fail(L"a lease acquires");
        }
        if (! counters(request, 0u, 4u, 4u, 0u, false))
            return fail(L"destroying a lease that holds releases");
        ++step;
        request.Release();
        if (! counters(request, 0u, 4u, 4u, 0u, false))
            return fail(L"a Release without an Acquire is ignored");
    }

    // The power API refuses: nothing throws, nothing is left half counted, and the next attempt tries again.
    {
        KeepAwakeSelfTestApi fake;
        PowerRequest request(fake.Api());
        KeepAwakeLease lease(request);

        ++step;
        fake.failCreate = true;
        apply(lease, running);
        if (! counters(request, 1u, 1u, 0u, 1u, false) || fake.setCalls != 0u || ! lease.Held())
            return fail(L"a refused create is counted and not held");
        if (request.GetCounters().lastError != ERROR_ACCESS_DENIED || ! request.GetCounters().failureLogged)
            return fail(L"the exact create error is retained and the one diagnostic is recorded");
        ++step;
        apply(lease, finished);
        if (! counters(request, 0u, 1u, 1u, 1u, false) || fake.clearCalls != 0u)
            return fail(L"release after a refused create clears nothing");
        ++step;
        fake.failCreate = false;
        fake.failSet    = true;
        apply(lease, running);
        if (! counters(request, 1u, 2u, 1u, 2u, false) || fake.createCalls != 2u || fake.setCalls != 1u)
            return fail(L"a refused set is counted and not held");
        if (request.GetCounters().lastError != ERROR_NOT_SUPPORTED || ! request.GetCounters().failureLogged)
            return fail(L"the exact set error is retained without resetting the diagnostic guard");
        ++step;
        apply(lease, finished);
        if (! counters(request, 0u, 2u, 2u, 2u, false) || fake.clearCalls != 0u)
            return fail(L"release after a refused set clears nothing");
        ++step;
        fake.failSet = false;
        apply(lease, running);
        if (! counters(request, 1u, 3u, 2u, 2u, true) || fake.createCalls != 2u || fake.setCalls != 2u)
            return fail(L"the next attempt succeeds with the handle created before");
        ++step;
        fake.failClear = true;
        apply(lease, finished);
        if (! counters(request, 0u, 3u, 3u, 3u, false) || fake.clearCalls != 1u)
            return fail(L"a refused clear is counted and the request is no longer claimed");
        DWORD handleFlags = 0u;
        if (request.GetCounters().lastError != ERROR_GEN_FAILURE || GetHandleInformation(fake.lastCreated, &handleFlags) != FALSE ||
            GetLastError() != ERROR_INVALID_HANDLE)
            return fail(L"a refused clear preserves its error and closes the kernel request handle");
        ++step;
        fake.failClear = false;
        apply(lease, running);
        if (! counters(request, 1u, 4u, 3u, 3u, true) || fake.createCalls != 3u || fake.setCalls != 3u)
            return fail(L"an Acquire after failed clear creates a fresh request instead of reusing leaked kernel state");
        apply(lease, finished);
        if (! counters(request, 0u, 4u, 4u, 3u, false) || fake.clearCalls != 2u)
            return fail(L"the replacement request clears normally with unchanged failure count");
    }

    // A set refused for the first holder is tried again for the next one, while the first still holds its share.
    {
        KeepAwakeSelfTestApi fake;
        PowerRequest request(fake.Api());
        KeepAwakeLease first(request);
        KeepAwakeLease second(request);

        ++step;
        fake.failSet = true;
        apply(first, running);
        if (! counters(request, 1u, 1u, 0u, 1u, false) || fake.setCalls != 1u)
            return fail(L"the first holder's refused set is counted and not held");
        ++step;
        fake.failSet = false;
        apply(second, running);
        if (! counters(request, 2u, 1u, 0u, 1u, true) || fake.createCalls != 1u || fake.setCalls != 2u)
            return fail(L"a second holder tries the refused set again");
        ++step;
        apply(first, finished);
        if (! counters(request, 1u, 1u, 0u, 1u, true) || fake.clearCalls != 0u)
            return fail(L"the request stays while one holder remains");
        ++step;
        apply(second, finished);
        if (! counters(request, 0u, 1u, 1u, 1u, false) || fake.clearCalls != 1u)
            return fail(L"the last holder releases the request the retry obtained");
    }
    // Deadline arithmetic is checked without a two-minute sleep.
    ++step;
    if (FileOperations::AwaitingAnswerWaitMilliseconds(0u) != FileOperations::kAwaitingAnswerQuietMs ||
        FileOperations::AwaitingAnswerWaitMilliseconds(FileOperations::kAwaitingAnswerQuietMs - 1u) != 1u ||
        FileOperations::AwaitingAnswerWaitMilliseconds(FileOperations::kAwaitingAnswerQuietMs) != INFINITE ||
        FileOperations::AwaitingAnswerWaitMilliseconds(7u, 10u) != 3u)
        return fail(L"quiet wait uses one remaining deadline and becomes event-only at the boundary");

    using Task   = FolderWindow::FileOperationState::Task;
    using Action = Task::ConflictAction;
    enum class WaitControl : uint8_t
    {
        Preanswered,
        Precancelled,
        QuietCancel,
        QuietResume,
        StopOnly,
        Spurious
    };
    for (const WaitControl control : {WaitControl::Preanswered,
                                      WaitControl::Precancelled,
                                      WaitControl::QuietCancel,
                                      WaitControl::QuietResume,
                                      WaitControl::StopOnly,
                                      WaitControl::Spurious})
    {
        ++step;
        const bool prepublishedDecision = control == WaitControl::Preanswered || control == WaitControl::Precancelled;
        const bool repeatsQuietWait     = control == WaitControl::QuietResume || control == WaitControl::Spurious;
        Task task(owner);
        // No operation slot, provider, real power request, owner posts or diagnostic publication.
        task._state = nullptr;
        task._dbgConflictQuietPeriodMs.store(25u, std::memory_order_relaxed);
        if (! task._conflictArbiter.decisionEvent || ! task._keepAwakeWorkEvent)
            return fail(L"owned conflict wait events could not be created");
        {
            std::scoped_lock lock(task._conflictArbiter.mutex);
            auto& prompt              = task._conflictArbiter.prompt;
            prompt.active             = true;
            prompt.generation         = 1u;
            prompt.buttonsPublishable = true;
            prompt.actions[0]         = Action::Skip;
            prompt.actions[1]         = Action::Cancel;
            prompt.actionCount        = 2u;
        }
        const auto answer = [&]() noexcept
        {
            std::scoped_lock lock(task._conflictArbiter.mutex);
            return FileOperations::ConflictBroker::TryAcceptLocked(
                task._conflictArbiter, 1u, Action::Skip, false, FileOperations::ConflictBroker::Placement::Published);
        };
        if (prepublishedDecision)
        {
            if (! answer())
                return fail(L"the before-wait decision could not be published");
            if (control == WaitControl::Precancelled)
                task.RequestCancel();
        }
        wil::unique_event_nothrow done;
        done.reset(CreateEventW(nullptr, TRUE, FALSE, nullptr));
        if (! done)
            return fail(L"owned completion event could not be created");
        std::atomic<Action> result{Action::None};
        std::jthread worker([&]() noexcept
        {
            const auto decision = FolderWindowFileOperationsStateInternal::WaitForConflictDecision(task, nullptr, Task::ConflictDecisionScope{}, nullptr);
            result.store(decision.first, std::memory_order_release);
            static_cast<void>(SetEvent(done.get()));
        });
        const auto drain = wil::scope_exit([&]() noexcept
        {
            task.RequestCancel();
            if (worker.joinable())
                worker.join();
        });
        if (! prepublishedDecision)
        {
            const auto quiet = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
                return task._dbgConflictDecisionInfiniteWaitCount.load(std::memory_order_acquire) >= 1u;
            }, {.timeout = SelfTest::Scale(std::chrono::seconds(5)), .operationName = L"private conflict wait reaches quiet deadline"});
            if (! quiet.conditionMet || ! task._awaitingAnswerQuiet.load(std::memory_order_acquire) || WaitForSingleObject(done.get(), 0u) != WAIT_TIMEOUT)
                return fail(L"quiet conflict wait must remain asleep until signaled");
            if (repeatsQuietWait)
            {
                if (control == WaitControl::QuietResume)
                    task.NoteKeepAwakeWork(GetTickCount64());
                else if (! SetEvent(task._conflictArbiter.decisionEvent.get()))
                    return fail(L"the spurious decision event could not be signaled");
                const auto quietAgain = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
                    return task._dbgConflictDecisionInfiniteWaitCount.load(std::memory_order_acquire) >= 2u;
                }, {.timeout = SelfTest::Scale(std::chrono::seconds(5)), .operationName = L"private conflict wait reenters quiet"});
                if (! quietAgain.conditionMet || ! task._awaitingAnswerQuiet.load(std::memory_order_acquire) ||
                    WaitForSingleObject(done.get(), 0u) != WAIT_TIMEOUT || ! answer())
                    return fail(L"a resumed stream or spurious signal must return to quiet before accepting the real decision");
            }
            else if (control == WaitControl::StopOnly)
                task._stopSource.request_stop(); // No RequestCancel/decision-event signal: the stop callback must wake it.
            else
                task.RequestCancel();
        }
        if (WaitForSingleObject(done.get(), 5'000u) != WAIT_OBJECT_0)
            return fail(L"decision or durable cancellation must wake the event-only wait");
        worker.join();
        const Action expected =
            control == WaitControl::Preanswered || control == WaitControl::QuietResume || control == WaitControl::Spurious ? Action::Skip : Action::Cancel;
        const Action actual                = result.load(std::memory_order_acquire);
        const bool awaitingDecision        = task._awaitingUserDecision.load(std::memory_order_acquire);
        const uint32_t calls               = task._dbgConflictDecisionWaitCount.load(std::memory_order_acquire);
        const uint32_t timeouts            = task._dbgConflictDecisionTimeoutCount.load(std::memory_order_acquire);
        const uint32_t signalWakes         = task._dbgConflictDecisionSignalCount.load(std::memory_order_acquire);
        const uint32_t quietWaits          = task._dbgConflictDecisionInfiniteWaitCount.load(std::memory_order_acquire);
        const uint32_t expectedSignalWakes = control == WaitControl::Precancelled ? 0u : 1u + static_cast<uint32_t>(repeatsQuietWait);
        // A timed wait can expire before the coarse tick count reaches the deadline.
        // Verify the real signal wakes and event-only waits independently of those timer resamples.
        if (actual != expected || awaitingDecision || timeouts > calls || calls - timeouts != signalWakes || signalWakes != expectedSignalWakes ||
            (prepublishedDecision ? timeouts != 0u : quietWaits != expectedSignalWakes))
        {
            return fail(std::format(L"conflict wait control={} expected={} actual={} awaiting={} calls={} timeouts={} quietWaits={} "
                                    L"signalWakes={} expectedSignalWakes={} quiet={} quietPeriodMs={}",
                                    static_cast<unsigned int>(control),
                                    static_cast<unsigned int>(expected),
                                    static_cast<unsigned int>(actual),
                                    awaitingDecision,
                                    calls,
                                    timeouts,
                                    quietWaits,
                                    signalWakes,
                                    expectedSignalWakes,
                                    task._awaitingAnswerQuiet.load(std::memory_order_acquire),
                                    task._dbgConflictQuietPeriodMs.load(std::memory_order_relaxed)));
        }
        Debug::Perf::Emit(L"FileOps.Power.ConflictWaitCalls", L"control,calls", 0u, static_cast<uint64_t>(control), calls, S_OK);
    }
    return true;
}

[[nodiscard]] uint64_t CountTestPolicyApplications(const std::vector<FolderWindow::FileOperationState::TaskDiagnosticEntry>& diagnostics,
                                                   uint64_t taskId,
                                                   FileOperations::ConflictAction action) noexcept
{
    uint64_t count = 0u;
    for (const auto& entry : diagnostics)
    {
        if (entry.taskId == taskId && entry.acceptedDecision.has_value() && entry.acceptedDecision->action == action)
            count += entry.acceptedDecision->origin == FileOperations::ConflictDecisionOrigin::User ? 1u : entry.acceptedDecision->appliedCount;
    }
    return count;
}

// Contextual decisions stay in Issues. The terminal outcomes must match the on-disk files.
[[nodiscard]] bool RunFileOperationBulkCollisionPoliciesSelfTest(SelfTestState& state) noexcept
{
    using State                 = FolderWindow::FileOperationState;
    using Action                = State::Task::ConflictAction;
    auto& fileOperations        = *state.fileOps;
    const auto& localFileSystem = state.fsLocal;
    wil::com_ptr<IFileSystemIO> io;
    const auto root = state.tempRoot / L"bulk-collision-policies";
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup                 = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const uint32_t originalSharedLimit = FileOperations::GetSharedParallelTransferLimit();
    SetSelfTestSharedTransferLimit(1u);
    const auto restoreSharedTransferLimit = wil::scope_exit([originalSharedLimit]() noexcept { SetSelfTestSharedTransferLimit(originalSharedLimit); });

    // Both grants must be active before the item that matches both reaches the arbiter.
    // Execution computes its worker budget from the runtime transfer limit.
    BeginSelfTestSharedTransferLimit(state, 1u);
    const auto restoreTransferLimit = wil::scope_exit([&state]() noexcept { RestoreSelfTestSharedTransferLimit(state); });

    // How the existing file compares with the incoming one. Dates differ by one day, far beyond the two-second
    // tolerance and the one-hour class.
    enum class CollisionPair : uint8_t
    {
        SameSizeAndDate,
        OtherSize,          // same date; the existing file is larger
        DestinationOlder,   // same size; the incoming file is newer
        DestinationNewer,   // same size; the incoming file is older
        DestinationSmaller, // same date; the incoming file is larger
        DestinationOlderAndSmaller,
    };
    struct Scenario final
    {
        const wchar_t* name       = L"";
        bool chooseSkipSame       = false; // the first matching prompt is answered Skip all with the same size and date
        bool chooseReplaceOlder   = false;
        bool chooseReplaceSmaller = false;
        Action laterOtherAnswer   = Action::Skip; // every other prompt after the first one, which is answered Skip
        std::vector<CollisionPair> pairs;
    };
    std::array<Scenario, 4u> scenarios{{
        {L"skip-same",
         true,
         false,
         false,
         Action::Overwrite,
         {CollisionPair::SameSizeAndDate,
          CollisionPair::SameSizeAndDate,
          CollisionPair::SameSizeAndDate,
          CollisionPair::OtherSize,
          CollisionPair::SameSizeAndDate,
          CollisionPair::SameSizeAndDate,
          CollisionPair::SameSizeAndDate,
          CollisionPair::OtherSize,
          CollisionPair::SameSizeAndDate,
          CollisionPair::SameSizeAndDate,
          CollisionPair::SameSizeAndDate,
          CollisionPair::SameSizeAndDate}},
        {L"replace-older",
         false,
         true,
         false,
         Action::Skip,
         {CollisionPair::DestinationOlder,
          CollisionPair::DestinationNewer,
          CollisionPair::DestinationOlder,
          CollisionPair::SameSizeAndDate,
          CollisionPair::DestinationOlder,
          CollisionPair::DestinationNewer,
          CollisionPair::DestinationOlder,
          CollisionPair::SameSizeAndDate}},
        {L"both",
         true,
         true,
         false,
         Action::Skip,
         {CollisionPair::SameSizeAndDate,
          CollisionPair::DestinationOlder,
          CollisionPair::SameSizeAndDate,
          CollisionPair::DestinationOlder,
          CollisionPair::DestinationNewer,
          CollisionPair::SameSizeAndDate,
          CollisionPair::DestinationOlder}},
        {L"matching-replacements",
         false,
         true,
         true,
         Action::Skip,
         {CollisionPair::DestinationOlder,
          CollisionPair::DestinationSmaller,
          CollisionPair::DestinationOlderAndSmaller,
          CollisionPair::DestinationSmaller,
          CollisionPair::DestinationNewer}},
    }};
    if (GetEnvVarTrimmed(L"REDSALAMANDER_FILEOPS_MEASURE_LOCAL_COLLECTION_SCALE") == L"1")
    {
        Scenario& skipSame        = scenarios.front();
        skipSame.name             = L"skip-same-500";
        skipSame.laterOtherAnswer = Action::Skip;
        skipSame.pairs.assign(500u, CollisionPair::SameSizeAndDate);
        skipSame.pairs[99u]  = CollisionPair::OtherSize;
        skipSame.pairs[249u] = CollisionPair::DestinationOlder;
        skipSame.pairs[399u] = CollisionPair::DestinationNewer;
    }
    constexpr uint64_t kBaseTicks = 133'500'000'000'000'000ull;
    constexpr uint64_t kDayTicks  = 864'000'000'000ull;
    const auto setLastWriteTime   = [](const std::filesystem::path& path, uint64_t ticks) noexcept
    {
        const wil::unique_hfile file(CreateFileW(path.c_str(),
                                                 FILE_WRITE_ATTRIBUTES,
                                                 FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                 nullptr,
                                                 OPEN_EXISTING,
                                                 FILE_ATTRIBUTE_NORMAL,
                                                 nullptr));
        FILETIME time{};
        time.dwLowDateTime  = static_cast<DWORD>(ticks & 0xFFFF'FFFFull);
        time.dwHighDateTime = static_cast<DWORD>(ticks >> 32u);
        return file.is_valid() && SetFileTime(file.get(), nullptr, nullptr, &time) != FALSE;
    };
    const std::string sourceBytes(64u, 's');
    const std::string sameSizeBytes(64u, 'd');
    const std::string otherSizeBytes(96u, 'd');
    const std::string smallerBytes(32u, 'd');
    const auto smaller = [](CollisionPair pair) noexcept
    { return pair == CollisionPair::DestinationSmaller || pair == CollisionPair::DestinationOlderAndSmaller; };
    const auto older = [](CollisionPair pair) noexcept { return pair == CollisionPair::DestinationOlder || pair == CollisionPair::DestinationOlderAndSmaller; };
    const auto originalDestination = [&](CollisionPair pair) noexcept -> const std::string&
    {
        if (smaller(pair))
            return smallerBytes;
        return pair == CollisionPair::OtherSize ? otherSizeBytes : sameSizeBytes;
    };

    bool passed            = true;
    unsigned int caseIndex = 0u;
    for (const Scenario& scenario : scenarios)
    {
        const auto caseRoot          = root / std::format(L"case-{}", caseIndex++);
        const auto sourceFolder      = caseRoot / L"source";
        const auto destinationFolder = caseRoot / L"destination";
        if (! RecreateEmptyDirectory(sourceFolder) || ! RecreateEmptyDirectory(destinationFolder))
            return false;
        std::vector<std::filesystem::path> sources;
        for (size_t index = 0u; index < scenario.pairs.size(); ++index)
        {
            const CollisionPair pair        = scenario.pairs[index];
            const auto source               = sourceFolder / std::format(L"item-{:02}.bin", index);
            const auto destination          = destinationFolder / source.filename();
            const uint64_t destinationTicks = older(pair)                               ? kBaseTicks - kDayTicks
                                              : pair == CollisionPair::DestinationNewer ? kBaseTicks + kDayTicks
                                                                                        : kBaseTicks;
            if (! WriteFileTextFsIo(io, source, sourceBytes) || ! WriteFileTextFsIo(io, destination, originalDestination(pair)) ||
                ! setLastWriteTime(source, kBaseTicks) || ! setLastWriteTime(destination, destinationTicks))
                return false;
            sources.push_back(source);
        }

        FileOperations::QualifiedEndpoint endpoint{
            .pluginId               = L"builtin/file-system",
            .instanceId             = L"host/default",
            .profileId              = L"local",
            .rootId                 = L"local-test-volume",
            .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
            .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
        };
        endpoint.verificationHostReadback = true;
        FileOperations::TransferPlan transfer{};
        transfer.intent              = FileOperations::TransferIntent::Copy;
        transfer.strategy            = FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint      = endpoint;
        transfer.destinationEndpoint = endpoint;
        for (const auto& source : sources)
            transfer.selectedItems.emplace_back().providerPath = source.native();
        transfer.destination.providerFolderPath = destinationFolder.native();
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._taskId                = 0x7E57'B600'0000'0000ull + caseIndex;
        task._operation             = FILESYSTEM_COPY;
        task._executionMode         = State::ExecutionMode::PerItem;
        task._fileSystem            = localFileSystem;
        task._sourcePluginId        = endpoint.pluginId;
        task._sourcePluginShortId   = L"file";
        task._sourceInstanceContext = endpoint.instanceId;
        for (const auto& source : sources)
        {
            task._sourcePaths.push_back(source);
            task._sourcePathAttributesHint.push_back(GetFileAttributesW(source.c_str()));
        }
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationFolder,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;

        // The executor blocks on each decision: answer from a second thread. Every published prompt is checked: each
        // A matching policy is the only additional action on this Copy and appears directly before Cancel.
        std::atomic<unsigned int> answered{0u};
        std::atomic<bool> offersMatchPairs{true};
        HRESULT executeHr = E_PENDING;
        {
            const std::jthread responder([&](const std::stop_token stop) noexcept
            {
                const auto listed = [](const auto& actions, size_t count, const Action action) noexcept
                {
                    const auto end = actions.begin() + static_cast<std::ptrdiff_t>(std::min(count, actions.size()));
                    return std::find(actions.begin(), end, action) != end;
                };
                uint64_t answeredGeneration = 0u;
                bool skipSameChosen         = false;
                bool replaceOlderChosen     = false;
                bool replaceSmallerChosen   = false;
                unsigned int otherAnswers   = 0u;
                while (! stop.stop_requested())
                {
                    if (const auto prompt = TryGetConflictPromptCopy(&task);
                        prompt.has_value() && prompt->generation != answeredGeneration && ! prompt->metadataLoading && prompt->buttonsPublishable)
                    {
                        const bool sameSizeAndDate = prompt->comparison.date == FileOperations::ConflictDateRelation::Same &&
                                                     prompt->comparison.size == FileOperations::ConflictSizeRelation::Same;
                        const bool incomingNewer   = prompt->comparison.date == FileOperations::ConflictDateRelation::Newer;
                        const bool offersSkipSame  = listed(prompt->actions, prompt->actionCount, Action::SkipSameSizeAndDate);
                        const bool incomingOlder   = prompt->comparison.date == FileOperations::ConflictDateRelation::Older;
                        const bool incomingLarger  = prompt->comparison.size == FileOperations::ConflictSizeRelation::Larger;
                        const bool incomingSmaller = prompt->comparison.size == FileOperations::ConflictSizeRelation::Smaller;
                        const std::array expectedRules{
                            std::pair{Action::SkipSameSizeAndDate, sameSizeAndDate},
                            std::pair{Action::ReplaceOlder, incomingNewer},
                            std::pair{Action::ReplaceNewer, incomingOlder},
                            std::pair{Action::ReplaceSmaller, incomingLarger},
                            std::pair{Action::ReplaceLarger, incomingSmaller},
                        };
                        const size_t matchingRules =
                            static_cast<size_t>(std::ranges::count_if(expectedRules, [](const auto& entry) noexcept { return entry.second; }));
                        const bool menu             = matchingRules > 1u;
                        const bool correctPlacement = std::ranges::all_of(expectedRules,
                                                                          [&](const auto& entry) noexcept
                        {
                            const auto [action, expected] = entry;
                            return listed(prompt->actions, prompt->actionCount, action) == expected &&
                                   listed(prompt->primaryActions, prompt->primaryActionCount, action) == (expected && ! menu) &&
                                   listed(prompt->overflowActions, prompt->overflowActionCount, action) == (expected && menu);
                        });
                        if (! correctPlacement || prompt->overflowActionCount != (menu ? matchingRules : 0u) || prompt->defaultAction != Action::Cancel ||
                            prompt->escapeAction != Action::Cancel)
                            offersMatchPairs.store(false, std::memory_order_release);
                        const bool takeSkipSame = offersSkipSame && scenario.chooseSkipSame && ! skipSameChosen;
                        const bool takeOlder    = incomingNewer && scenario.chooseReplaceOlder && ! replaceOlderChosen;
                        const bool takeSmaller  = incomingLarger && scenario.chooseReplaceSmaller && ! replaceSmallerChosen && ! takeOlder;
                        const Action answer     = takeSkipSame         ? Action::SkipSameSizeAndDate
                                                  : takeOlder          ? Action::ReplaceOlder
                                                  : takeSmaller        ? Action::ReplaceSmaller
                                                  : otherAnswers == 0u ? Action::Skip
                                                                       : scenario.laterOtherAnswer;
                        // An answer the prompt does not offer is a failure, answered Cancel so the case cannot hang.
                        const bool answerOffered = listed(prompt->actions, prompt->actionCount, answer);
                        if (! answerOffered)
                            offersMatchPairs.store(false, std::memory_order_release);
                        if (task.SubmitConflictDecision(prompt->generation, answerOffered ? answer : Action::Cancel, false))
                        {
                            answeredGeneration = prompt->generation;
                            answered.fetch_add(1u, std::memory_order_acq_rel);
                            if (takeSkipSame)
                                skipSameChosen = true;
                            else if (takeOlder)
                                replaceOlderChosen = true;
                            else if (takeSmaller)
                                replaceSmallerChosen = true;
                            else
                                ++otherAnswers;
                        }
                    }
                    Sleep(2);
                }
            });
            executeHr = task.ExecuteOperation();
        }
        const HRESULT finalHr = task.FinalizeTypedItemResults(executeHr);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);

        // What each pair must have become, in item order.
        size_t expectedPrompts        = 0u;
        size_t expectedSkipSame       = 0u;
        size_t expectedReplaceOlder   = 0u;
        size_t expectedReplaceSmaller = 0u;
        size_t expectedReplaced       = 0u;
        size_t expectedSkipped        = 0u;
        size_t otherPrompts           = 0u;
        bool skipSameSeen             = false;
        bool replaceOlderSeen         = false;
        bool replaceSmallerSeen       = false;
        bool bytesMatch               = true;
        for (size_t index = 0u; index < scenario.pairs.size(); ++index)
        {
            const CollisionPair pair = scenario.pairs[index];
            bool replaced            = false;
            if (pair == CollisionPair::SameSizeAndDate && scenario.chooseSkipSame)
            {
                ++expectedSkipSame;
                if (! skipSameSeen)
                {
                    skipSameSeen = true;
                    ++expectedPrompts;
                }
            }
            else if (older(pair) && scenario.chooseReplaceOlder)
            {
                ++expectedReplaceOlder;
                replaced = true;
                if (! replaceOlderSeen)
                {
                    replaceOlderSeen = true;
                    ++expectedPrompts;
                }
            }
            else if (smaller(pair) && scenario.chooseReplaceSmaller)
            {
                ++expectedReplaceSmaller;
                replaced = true;
                if (! replaceSmallerSeen)
                {
                    replaceSmallerSeen = true;
                    ++expectedPrompts;
                }
            }
            else
            {
                ++expectedPrompts;
                replaced = otherPrompts != 0u && scenario.laterOtherAnswer == Action::Overwrite;
                ++otherPrompts;
            }
            if (replaced)
                ++expectedReplaced;
            else
                ++expectedSkipped;
            std::string actualSource;
            std::string actualDestination;
            const auto& destinationBefore = originalDestination(pair);
            bytesMatch                    = bytesMatch && ReadFileTextFsIo(io, sources[index], actualSource) && actualSource == sourceBytes &&
                                            ReadFileTextFsIo(io, destinationFolder / sources[index].filename(), actualDestination) &&
                                            actualDestination == (replaced ? sourceBytes : destinationBefore);
        }
        size_t destinationEntries = 0u;
        size_t leftoverEntries    = 0u;
        std::error_code error;
        for (std::filesystem::directory_iterator it(destinationFolder, error), end; ! error && it != end; it.increment(error))
        {
            ++destinationEntries;
            const std::wstring leaf = it->path().filename().native();
            if (FileOperationArtifacts::HasPossibleArtifactName(leaf))
                ++leftoverEntries;
        }
        const size_t cachedDecisions =
            static_cast<size_t>(std::ranges::count_if(task._conflictArbiter.decisionCache, [](const auto& entry) noexcept { return entry.has_value(); }));
        const bool grants =
            (task._conflictArbiter.PolicyGeneration(State::Task::ConflictArbiter::Policy::SkipSameSizeAndDate) != 0u) == scenario.chooseSkipSame &&
            (task._conflictArbiter.PolicyGeneration(State::Task::ConflictArbiter::Policy::ReplaceOlder) != 0u) == scenario.chooseReplaceOlder &&
            (task._conflictArbiter.PolicyGeneration(State::Task::ConflictArbiter::Policy::ReplaceSmaller) != 0u) == scenario.chooseReplaceSmaller;
        const bool prompts              = answered.load(std::memory_order_acquire) == expectedPrompts && task._perf.conflictPromptCount == expectedPrompts;
        const auto& diagnostics         = summary.issueDiagnostics;
        const uint64_t skipDecisions    = CountTestPolicyApplications(diagnostics, task._taskId, Action::SkipSameSizeAndDate);
        const uint64_t olderDecisions   = CountTestPolicyApplications(diagnostics, task._taskId, Action::ReplaceOlder);
        const uint64_t smallerDecisions = CountTestPolicyApplications(diagnostics, task._taskId, Action::ReplaceSmaller);
        const bool counts = skipDecisions == expectedSkipSame && olderDecisions == expectedReplaceOlder && smallerDecisions == expectedReplaceSmaller &&
                            summary.confirmedOlderReplacementCount == expectedReplaceOlder && summary.skippedItemCount == expectedSkipped &&
                            summary.publishedItemCount == expectedReplaced && summary.failedItemCount == 0u;
        const unsigned int concurrency = task._perItemMaxConcurrency;
        const bool matches = concurrency == 1u && prompts && offersMatchPairs.load(std::memory_order_acquire) && counts && grants && cachedDecisions == 0u &&
                             bytesMatch && destinationEntries == scenario.pairs.size() && leftoverEntries == 0u &&
                             executeHr != HRESULT_FROM_WIN32(ERROR_CANCELLED);
        AppendLog(std::format(L"Bulk collision policies {}: execute=0x{:08X} final=0x{:08X} prompts={}/{} answered={} offers={} skippedSame={}/{} "
                              L"replacedOlder={}/{} replacedSmaller={}/{} skipped={}/{} published={}/{} failed={} cached={} grants={} "
                              L"bytes={} entries={} leftovers={} concurrency={}/1 passed={}",
                              scenario.name,
                              static_cast<unsigned long>(executeHr),
                              static_cast<unsigned long>(finalHr),
                              static_cast<uint64_t>(task._perf.conflictPromptCount),
                              expectedPrompts,
                              answered.load(std::memory_order_acquire),
                              offersMatchPairs.load(std::memory_order_acquire),
                              skipDecisions,
                              expectedSkipSame,
                              olderDecisions,
                              expectedReplaceOlder,
                              smallerDecisions,
                              expectedReplaceSmaller,
                              summary.skippedItemCount,
                              expectedSkipped,
                              summary.publishedItemCount,
                              expectedReplaced,
                              summary.failedItemCount,
                              cachedDecisions,
                              grants,
                              bytesMatch,
                              destinationEntries,
                              leftoverEntries,
                              concurrency,
                              matches));
        passed = matches && passed;
    }
    return passed;
}

// I63 D-5: Delete source where the source's location has no Recycle Bin. The Local provider's self-test seam
// Qualified unavailability grants the source endpoint once. Oversized files ask independently.
// Each permanent delete still checks its source and its distinctness from the destination.
[[nodiscard]] bool RunFileOperationDiscardSourceWithoutRecycleBinSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                          const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                          const std::filesystem::path& testRoot) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    wil::com_ptr<IFileSystemIO> io;
    const auto root = testRoot / L"discard-source-no-recycle-bin";
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });

    // The card and the decision mirror ask it in the same words; Skip reads Keep source only on this Move question.
    {
        FileOperations::ConflictPromptTextFacts questionFacts{};
        questionFacts.operation = FILESYSTEM_MOVE;
        questionFacts.bucket    = static_cast<uint8_t>(FileOperations::ConflictClass::RecycleUnavailable);
        questionFacts.status    = COPYENGINE_E_RECYCLE_BIN_NOT_FOUND;
        const bool knownWords =
            FileOperations::BuildConflictPromptQuestion(questionFacts) == LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_MOVE_SOURCE_NO_RECYCLE_BIN) &&
            FileOperations::FormatConflictActionLabel(Action::Skip, FileOperations::ConflictClass::RecycleUnavailable, FILESYSTEM_MOVE) ==
                LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_BTN_KEEP_SOURCE);
        questionFacts.bucket = static_cast<uint8_t>(FileOperations::ConflictClass::RecycleFailed);
        questionFacts.status = COPYENGINE_E_RECYCLE_SIZE_TOO_BIG;
        const bool words     = knownWords &&
                               FileOperations::BuildConflictPromptQuestion(questionFacts) == LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_RECYCLE_BIN) &&
                               FileOperations::FormatConflictActionLabel(Action::Skip, FileOperations::ConflictClass::RecycleFailed, FILESYSTEM_MOVE) ==
                                   LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_BTN_KEEP_SOURCE) &&
                               FileOperations::FormatConflictActionLabel(Action::Skip, FileOperations::ConflictClass::RecycleFailed, FILESYSTEM_DELETE) ==
                                   LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_BTN_SKIP);
        if (! words)
        {
            AppendLog(L"Delete source without a Recycle Bin: the question's words or its Keep source button are wrong.");
            return false;
        }
    }

    enum class Shape : uint8_t
    {
        DeletePermanently,     // two files, answered Permanently delete
        KeepOversizedSources,  // two files, each answered Keep source
        KeepUnavailableSource, // no Recycle Bin; Keep source lets the ordinary sibling move
        RefusedRecycle,        // Recycle returns an exact refusal; the ordinary sibling still moves
        KeepRefusedSource,     // the retry also refuses; Keep source lets the sibling move
        DeleteRefusedSource,   // the retry also refuses; only the approved source is deleted permanently
        SourceChanged,         // the source is rewritten while the question is open
        DestinationIsSource,   // the destination becomes a second name of the source while the question is open
        CancelQuestion,        // the question is answered Cancel: the task is canceled and every source stays
    };
    struct Scenario final
    {
        const wchar_t* name        = L"";
        Shape shape                = Shape::DeletePermanently;
        bool knownUnavailable      = false;
        Action contextualRule      = Action::None;
        bool differentDates        = false;
        bool parallelCancel        = false;
        bool skipWithApplyToAll    = false;
        bool discardWithApplyToAll = false;
    };
    static constexpr std::array kScenarios{
        Scenario{L"delete-permanently", Shape::DeletePermanently},
        Scenario{.name = L"delete-permanently-with-same-size-and-date-checkbox", .discardWithApplyToAll = true},
        Scenario{L"delete-permanently-with-contextual-rule", Shape::DeletePermanently, false, Action::DiscardSourceSameSizeAndDate},
        Scenario{L"delete-permanently-with-matching-name-rule", Shape::DeletePermanently, false, Action::DiscardSourceMatchingNames},
        Scenario{L"delete-permanently-with-same-size-checkbox", Shape::DeletePermanently, false, Action::None, true},
        Scenario{L"delete-permanently-with-same-size-rule", Shape::DeletePermanently, false, Action::DiscardSourceSameSize, true},
        Scenario{L"delete-permanently-with-same-comparison", Shape::DeletePermanently, false, Action::DiscardSourceSameComparison},
        Scenario{
            .name = L"delete-permanently-with-same-comparison-checkbox", .contextualRule = Action::DiscardSourceSameComparison, .discardWithApplyToAll = true},
        Scenario{.name               = L"skip-all-retires-delete-source-comparison",
                 .shape              = Shape::DeletePermanently,
                 .contextualRule     = Action::DiscardSourceSameComparison,
                 .skipWithApplyToAll = true},
        Scenario{L"keep-unavailable-source", Shape::KeepUnavailableSource},
        Scenario{L"keep-capability-unavailable-source", Shape::KeepUnavailableSource, true},
        Scenario{L"recycle-access-denied", Shape::RefusedRecycle},
        Scenario{L"keep-after-recycle-retry", Shape::KeepRefusedSource},
        Scenario{L"delete-after-recycle-retry", Shape::DeleteRefusedSource},
        Scenario{L"keep-oversized-source", Shape::KeepOversizedSources},
        Scenario{L"source-changed", Shape::SourceChanged},
        Scenario{L"destination-is-source", Shape::DestinationIsSource},
        Scenario{L"cancel-question", Shape::CancelQuestion},
        Scenario{.name = L"cancel-question-concurrent", .shape = Shape::CancelQuestion, .parallelCancel = true},
        Scenario{L"known-unavailable", Shape::SourceChanged, true},
    };
    constexpr uint64_t kTicks   = 133'500'000'000'000'000ull;
    const auto setLastWriteTime = [](const std::filesystem::path& path, uint64_t ticks) noexcept
    {
        const wil::unique_hfile file(CreateFileW(path.c_str(),
                                                 FILE_WRITE_ATTRIBUTES,
                                                 FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                 nullptr,
                                                 OPEN_EXISTING,
                                                 FILE_ATTRIBUTE_NORMAL,
                                                 nullptr));
        FILETIME time{};
        time.dwLowDateTime  = static_cast<DWORD>(ticks & 0xFFFF'FFFFull);
        time.dwHighDateTime = static_cast<DWORD>(ticks >> 32u);
        return file.is_valid() && SetFileTime(file.get(), nullptr, nullptr, &time) != FALSE;
    };
    const std::string sourceBytes(64u, 's');
    const std::string destinationBytes(64u, 'd');
    const std::string changedBytes(101u, 'x');
    const std::string differentSizeBytes(48u, 'd');
    constexpr uint64_t kDayTicks = 864'000'000'000ull;
    struct ComparisonPair final
    {
        uint64_t destinationTime;
        size_t destinationSize;
        bool removeSource;
    };
    constexpr std::array<ComparisonPair, 6u> comparisonPairs{{
        {kTicks + kDayTicks, 96u, true},
        {kTicks + 2u * kDayTicks, 128u, true},
        {kTicks - kDayTicks, 96u, false},
        {kTicks + kDayTicks, 48u, false},
        {kTicks + 3u * kDayTicks, 112u, true},
        {kTicks - kDayTicks, 48u, false},
    }};
    constexpr size_t kFirstChangedComparison = 2u;
    const auto holds                         = [&io](const std::filesystem::path& path, const std::string& expected) noexcept
    {
        std::string actual;
        return ReadFileTextFsIo(io, path, actual) && actual == expected;
    };

    bool passed            = true;
    unsigned int caseIndex = 0u;
    for (const Scenario& scenario : kScenarios)
    {
        const bool oversized          = scenario.shape == Shape::KeepOversizedSources;
        const bool compareBoth        = scenario.contextualRule == Action::DiscardSourceSameComparison;
        const bool keepUnavailable    = scenario.shape == Shape::KeepUnavailableSource;
        const bool recycleRefused     = scenario.shape == Shape::RefusedRecycle;
        const bool keepRefused        = scenario.shape == Shape::KeepRefusedSource;
        const bool deleteRefused      = scenario.shape == Shape::DeleteRefusedSource;
        const bool askAfterRefusal    = keepRefused || deleteRefused;
        const bool independentSibling = keepUnavailable || recycleRefused || askAfterRefusal;
        const bool twoFiles           = scenario.shape == Shape::DeletePermanently || oversized || scenario.shape == Shape::CancelQuestion;
        const auto caseRoot           = root / std::format(L"case-{}", caseIndex++);
        const auto sourceFolder       = caseRoot / L"source";
        const auto destinationFolder  = caseRoot / L"destination";
        if (! RecreateEmptyDirectory(sourceFolder) || ! RecreateEmptyDirectory(destinationFolder))
            return false;
        // The size rule repeats even if the second pair reverses which file is newer.
        std::vector<std::filesystem::path> sources;
        const size_t fileCount = compareBoth                                 ? comparisonPairs.size()
                                 : scenario.differentDates || recycleRefused ? 3u
                                 : twoFiles || independentSibling            ? 2u
                                                                             : 1u;
        for (size_t index = 0u; index < fileCount; ++index)
        {
            const auto source               = sourceFolder / std::format(L"reel-{:02}.bin", index);
            const auto destination          = destinationFolder / source.filename();
            const uint64_t destinationTime  = compareBoth                 ? comparisonPairs[index].destinationTime
                                              : ! scenario.differentDates ? kTicks
                                              : index == 0u               ? kTicks - kDayTicks
                                                                          : kTicks + kDayTicks;
            const std::string occupantBytes = compareBoth   ? std::string(comparisonPairs[index].destinationSize, 'd')
                                              : index == 2u ? differentSizeBytes
                                                            : destinationBytes;
            const bool colliding            = ! independentSibling || index == 0u || (recycleRefused && index == 1u);
            if (! WriteFileTextFsIo(io, source, sourceBytes) || ! setLastWriteTime(source, kTicks) ||
                (colliding && (! WriteFileTextFsIo(io, destination, occupantBytes) || ! setLastWriteTime(destination, destinationTime))))
                return false;
            sources.push_back(source);
        }
        const auto firstDestination = destinationFolder / sources.front().filename();

        const auto replacement = [](bool enable, std::wstring_view value) -> std::optional<std::wstring_view>
        {
            if (enable)
                return value;
            return std::nullopt;
        };
        std::wstring sourcePaths = sources.front().native();
        if (twoFiles)
            sourcePaths.append(L"|").append(sources[1].native());
        if (compareBoth)
            sourcePaths.append(L"|").append(sources[4].native());
        const RedSalamander::TestSupport::ScopedEnvironmentVariable recycleUnavailable(
            L"REDSALAMANDER_FILEOPS_RECYCLE_PERSISTENT_UNAVAILABLE_PATH",
            replacement(! scenario.knownUnavailable && ! oversized && ! recycleRefused && ! askAfterRefusal, sourcePaths));
        const RedSalamander::TestSupport::ScopedEnvironmentVariable knownUnavailable(L"REDSALAMANDER_FILEOPS_RECYCLE_CAPABILITY_UNAVAILABLE_PATH",
                                                                                     replacement(scenario.knownUnavailable, sources.front().native()));
        const RedSalamander::TestSupport::ScopedEnvironmentVariable oversizedItems(L"REDSALAMANDER_FILEOPS_RECYCLE_OVERSIZED_PATH",
                                                                                   replacement(oversized, sourcePaths));
        const RedSalamander::TestSupport::ScopedEnvironmentVariable refusedRecycle(L"REDSALAMANDER_FILEOPS_RECYCLE_FAIL_DIRECTORY",
                                                                                   replacement(recycleRefused || askAfterRefusal, sourceFolder.native()));
        FileOperations::QualifiedEndpoint endpoint{
            .pluginId               = L"builtin/file-system",
            .instanceId             = L"host/default",
            .profileId              = L"local",
            .rootId                 = L"local-test-volume",
            .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
            .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
        };
        endpoint.verificationHostReadback = true;
        FileOperations::TransferPlan transfer{};
        transfer.intent   = FileOperations::TransferIntent::Move;
        transfer.strategy = FileOperations::OperationStrategy::Managed;
        // The executor derives concurrency at dispatch. Verify is the real one-worker
        // route. With parallelism enabled either sibling can reach a collision first.
        transfer.options.verifyAfterCopy =
            (scenario.shape == Shape::CancelQuestion && ! scenario.parallelCancel) || scenario.differentDates || compareBoth || independentSibling;
        transfer.sourceEndpoint      = endpoint;
        transfer.destinationEndpoint = endpoint;
        for (const auto& source : sources)
            transfer.selectedItems.emplace_back().providerPath = source.native();
        transfer.destination.providerFolderPath = destinationFolder.native();
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._operation             = FILESYSTEM_MOVE;
        task._flags                 = recycleRefused ? FILESYSTEM_FLAG_CONTINUE_ON_ERROR : FILESYSTEM_FLAG_NONE;
        task._executionMode         = State::ExecutionMode::PerItem;
        task._fileSystem            = localFileSystem;
        task._sourcePluginId        = endpoint.pluginId;
        task._sourcePluginShortId   = L"file";
        task._sourceInstanceContext = endpoint.instanceId;
        for (const auto& source : sources)
        {
            task._sourcePaths.push_back(source);
            task._sourcePathAttributesHint.push_back(GetFileAttributesW(source.c_str()));
        }
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationFolder,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;

        // The executor blocks on each decision: answer from a second thread. Answer with the direct action or the
        // scenario's explicit rule. Answer the separate Recycle question after the scenario's change, if any. An
        // answer that is not offered is a failure, answered Cancel so the case cannot hang.
        std::atomic<unsigned int> collisionAnswers{0u};
        std::atomic<unsigned int> questionAnswers{0u};
        unsigned int collisionsBeforeCancel = 0u;
        std::atomic<bool> answersOffered{true};
        std::atomic<bool> questionShape{true};
        std::atomic<bool> intervened{false};
        HRESULT executeHr = E_PENDING;
        {
            const std::jthread responder([&](const std::stop_token stop) noexcept
            {
                const auto listed = [](const auto& actions, size_t count, const Action action) noexcept
                {
                    const auto end = actions.begin() + static_cast<std::ptrdiff_t>(std::min(count, actions.size()));
                    return std::find(actions.begin(), end, action) != end;
                };
                uint64_t answeredGeneration = 0u;
                while (! stop.stop_requested())
                {
                    if (const auto prompt = TryGetConflictPromptCopy(&task);
                        prompt.has_value() && prompt->generation != answeredGeneration && ! prompt->metadataLoading && prompt->buttonsPublishable)
                    {
                        const bool question = prompt->deferredConsent;
                        Action answer       = scenario.contextualRule == Action::None ? Action::DiscardSource : scenario.contextualRule;
                        bool applyToAll     = twoFiles && (scenario.differentDates || scenario.discardWithApplyToAll);
                        if (question)
                        {
                            const auto expectedBucket =
                                oversized || askAfterRefusal ? FileOperations::ConflictClass::RecycleFailed : FileOperations::ConflictClass::RecycleUnavailable;
                            const HRESULT expectedStatus = oversized                   ? COPYENGINE_E_RECYCLE_SIZE_TOO_BIG
                                                           : askAfterRefusal           ? E_ACCESSDENIED
                                                           : scenario.knownUnavailable ? HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)
                                                                                       : COPYENGINE_E_RECYCLE_BIN_NOT_FOUND;
                            if (prompt->bucket != expectedBucket || prompt->status != expectedStatus || prompt->actionCount != 3u ||
                                ! listed(prompt->actions, prompt->actionCount, Action::PermanentDelete) ||
                                ! listed(prompt->actions, prompt->actionCount, Action::Skip) || listed(prompt->actions, prompt->actionCount, Action::SkipAll) ||
                                prompt->applyToAllEligible ||
                                prompt->primaryActions[prompt->primaryActionCount == 0u ? 0u : prompt->primaryActionCount - 1u] != Action::Cancel ||
                                prompt->defaultAction != Action::Cancel || prompt->escapeAction != Action::Cancel)
                                questionShape.store(false, std::memory_order_release);
                            if (! oversized && prompt->bucket == FileOperations::ConflictClass::RecycleUnavailable)
                            {
                                const bool acceptedSkipAll = task.SubmitConflictDecision(prompt->generation, Action::SkipAll, true);
                                if (acceptedSkipAll)
                                {
                                    questionShape.store(false, std::memory_order_release);
                                    task.RequestCancel();
                                    return;
                                }
                            }
                            if (scenario.shape == Shape::SourceChanged && ! intervened.load(std::memory_order_acquire))
                            {
                                const wil::unique_hfile rewritten(
                                    CreateFileW(sources.front().c_str(), GENERIC_WRITE, 0u, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr));
                                DWORD written = 0u;
                                intervened.store(
                                    rewritten &&
                                        WriteFile(rewritten.get(), changedBytes.data(), static_cast<DWORD>(changedBytes.size()), &written, nullptr) != FALSE &&
                                        written == changedBytes.size(),
                                    std::memory_order_release);
                            }
                            else if (scenario.shape == Shape::DestinationIsSource && ! intervened.load(std::memory_order_acquire))
                            {
                                // Both names lie inside this case's sandbox folder; the guarded helper checks it.
                                std::error_code linkError;
                                intervened.store(DeleteFileW(firstDestination.c_str()) != FALSE &&
                                                     Common::Testing::CreateSandboxedHardLink(firstDestination, sources.front(), linkError),
                                                 std::memory_order_release);
                            }
                            if (scenario.shape == Shape::CancelQuestion)
                                collisionsBeforeCancel = collisionAnswers.load(std::memory_order_acquire);
                            answer     = oversized || keepUnavailable || keepRefused ? Action::Skip
                                         : scenario.shape == Shape::CancelQuestion   ? Action::Cancel
                                                                                     : Action::PermanentDelete;
                            applyToAll = false;
                        }
                        else if (compareBoth)
                        {
                            const auto leaf  = std::filesystem::path(prompt->sourcePath).filename();
                            const auto found = std::ranges::find(sources, leaf, [](const auto& source) { return source.filename(); });
                            if (found == sources.end())
                            {
                                answersOffered.store(false, std::memory_order_release);
                                task.RequestCancel();
                                return;
                            }
                            const auto index   = static_cast<size_t>(found - sources.begin());
                            const auto& pair   = comparisonPairs[index];
                            const bool smaller = sourceBytes.size() < pair.destinationSize;
                            const bool older   = kTicks < pair.destinationTime;
                            const auto inRules = [&](Action action) noexcept { return listed(prompt->overflowActions, prompt->overflowActionCount, action); };
                            const bool sawCorrectRules = inRules(Action::DiscardSourceSameComparison) && inRules(Action::DiscardSourceMatchingNames) &&
                                                         inRules(Action::DiscardSourceSmaller) == smaller && inRules(Action::DiscardSourceLarger) != smaller &&
                                                         inRules(Action::DiscardSourceOlder) == older && inRules(Action::DiscardSourceNewer) != older &&
                                                         prompt->defaultAction == Action::Cancel && prompt->escapeAction == Action::Cancel;
                            if (! sawCorrectRules || (index != 0u && pair.removeSource))
                                answersOffered.store(false, std::memory_order_release);
                            answer =
                                index == 0u ? (scenario.discardWithApplyToAll ? Action::DiscardSource : Action::DiscardSourceSameComparison) : Action::Skip;
                            // A one-item Skip keeps the comparison. A new task-wide Skip replaces it.
                            applyToAll = (scenario.discardWithApplyToAll && index == 0u) || (scenario.skipWithApplyToAll && index == kFirstChangedComparison);
                        }
                        else if ((scenario.differentDates && prompt->sourcePath == sources.back().native()) ||
                                 (recycleRefused && std::filesystem::path(prompt->sourcePath).filename() == sources[1].filename()))
                        {
                            answer     = Action::Skip;
                            applyToAll = false;
                        }
                        if (! listed(prompt->actions, prompt->actionCount, answer))
                        {
                            answersOffered.store(false, std::memory_order_release);
                            answer     = Action::Cancel;
                            applyToAll = false;
                        }
                        const bool useCheckbox = scenario.differentDates || scenario.discardWithApplyToAll;
                        if (applyToAll && useCheckbox && ! prompt->applyToAllChecked)
                            task.ToggleConflictApplyToAllChecked(prompt->generation);
                        const std::optional<bool> repeat = useCheckbox ? std::nullopt : std::optional<bool>{applyToAll};
                        if (task.SubmitConflictDecision(prompt->generation, answer, repeat))
                        {
                            answeredGeneration = prompt->generation;
                            (question ? questionAnswers : collisionAnswers).fetch_add(1u, std::memory_order_acq_rel);
                        }
                    }
                    Sleep(2);
                }
            });
            executeHr = task.ExecuteOperation();
        }
        const HRESULT finalHr = task.FinalizeTypedItemResults(executeHr);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        size_t grantCount  = 0u;
        {
            const std::scoped_lock lock(task._conflictArbiter.mutex);
            grantCount = task._conflictArbiter.recycleUnavailableGrants.size();
        }

        bool outcome = false;
        switch (scenario.shape)
        {
            case Shape::DeletePermanently:
            {
                bool all = true;
                for (size_t index = 0u; index < sources.size(); ++index)
                {
                    const auto& source = sources[index];
                    if (compareBoth)
                    {
                        const auto& pair        = comparisonPairs[index];
                        const bool shouldRemove = pair.removeSource && (! scenario.skipWithApplyToAll || index < kFirstChangedComparison);
                        std::error_code error;
                        const bool sourceAsExpected = shouldRemove ? ! std::filesystem::exists(source, error) && ! error : holds(source, sourceBytes);
                        all = all && sourceAsExpected && holds(destinationFolder / source.filename(), std::string(pair.destinationSize, 'd'));
                        continue;
                    }
                    if (index == 2u)
                    {
                        all = all && holds(source, sourceBytes) && holds(destinationFolder / source.filename(), differentSizeBytes);
                        continue;
                    }
                    std::error_code error;
                    all = all && ! std::filesystem::exists(source, error) && ! error && holds(destinationFolder / source.filename(), destinationBytes);
                }
                const unsigned long removed = compareBoth && ! scenario.skipWithApplyToAll ? 3u : 2u;
                outcome = all && grantCount == 1u && summary.alreadyThereSourceRemovedCount == removed && summary.removedSourceCount == removed &&
                          summary.publishedItemCount == 0u && summary.failedItemCount == 0u &&
                          (compareBoth               ? summary.skippedItemCount == comparisonPairs.size() - removed && ! task.CancelRequestedDurable()
                           : scenario.differentDates ? summary.skippedItemCount == 1u && ! task.CancelRequestedDurable()
                                                     : finalHr == S_OK);
                break;
            }
            case Shape::KeepUnavailableSource:
            case Shape::RefusedRecycle:
            case Shape::KeepRefusedSource:
            case Shape::DeleteRefusedSource:
            {
                std::error_code error;
                const auto sibling = sources.back();
                const bool sourceAsExpected =
                    deleteRefused ? ! std::filesystem::exists(sources.front(), error) && ! error : holds(sources.front(), sourceBytes);
                const bool nextCollisionSafe =
                    ! recycleRefused || (holds(sources[1], sourceBytes) && holds(destinationFolder / sources[1].filename(), destinationBytes));
                outcome = sourceAsExpected && holds(firstDestination, destinationBytes) && ! std::filesystem::exists(sibling, error) && ! error &&
                          holds(destinationFolder / sibling.filename(), sourceBytes) && grantCount == 0u && nextCollisionSafe &&
                          summary.alreadyThereSourceRemovedCount == (deleteRefused ? 1u : 0u) && summary.publishedItemCount == 1u &&
                          summary.failedItemCount == (recycleRefused ? 1u : 0u) && summary.skippedItemCount == (deleteRefused ? 0u : 1u) &&
                          ! task.CancelRequestedDurable();
                break;
            }
            case Shape::KeepOversizedSources:
            {
                bool all = true;
                for (const auto& source : sources)
                    all = all && holds(source, sourceBytes) && holds(destinationFolder / source.filename(), destinationBytes);
                outcome = all && grantCount == 0u && summary.alreadyThereSourceRemovedCount == 0u && summary.removedSourceCount == 0u &&
                          summary.failedItemCount == 0u && executeHr != HRESULT_FROM_WIN32(ERROR_CANCELLED);
                break;
            }
            case Shape::SourceChanged:
                outcome = intervened.load(std::memory_order_acquire) && holds(sources.front(), changedBytes) && holds(firstDestination, destinationBytes) &&
                          grantCount == 1u && summary.alreadyThereSourceRemovedCount == 0u && summary.removedSourceCount == 0u &&
                          summary.failedItemCount == 1u && summary.skippedItemCount == 0u && summary.retainedSourceCount == 1u &&
                          summary.unknownSourceCount == 0u && summary.publishedItemCount == 0u && executeHr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) &&
                          finalHr == executeHr;
                break;
            case Shape::DestinationIsSource:
                outcome = intervened.load(std::memory_order_acquire) && holds(sources.front(), sourceBytes) && holds(firstDestination, sourceBytes) &&
                          grantCount == 1u && summary.alreadyThereSourceRemovedCount == 0u && summary.removedSourceCount == 0u &&
                          summary.failedItemCount == 1u && summary.skippedItemCount == 0u && summary.retainedSourceCount == 1u &&
                          summary.unknownSourceCount == 0u && summary.publishedItemCount == 0u && executeHr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) &&
                          finalHr == executeHr;
                break;
            case Shape::CancelQuestion:
            {
                // Cancel stops the task and releases any sibling waiting for the answer.
                bool all = true;
                for (const auto& source : sources)
                    all = all && holds(source, sourceBytes) && holds(destinationFolder / source.filename(), destinationBytes);
                outcome = all && grantCount == 0u && task.CancelRequestedDurable() && executeHr == HRESULT_FROM_WIN32(ERROR_CANCELLED) &&
                          finalHr == executeHr && summary.alreadyThereSourceRemovedCount == 0u && summary.removedSourceCount == 0u &&
                          summary.retainedSourceCount == sources.size() && summary.skippedItemCount == 0u && summary.failedItemCount == 0u &&
                          collisionsBeforeCancel >= 1u && collisionsBeforeCancel <= sources.size() &&
                          (scenario.parallelCancel || task._effectiveConcurrencyBudget.load(std::memory_order_acquire) == 1u);
                break;
            }
        }
        const unsigned int expectedQuestions = recycleRefused ? 0u : oversized ? 2u : 1u;
        const bool repeatOneShotPrompt =
            scenario.contextualRule == Action::None && twoFiles && scenario.shape != Shape::CancelQuestion && ! scenario.discardWithApplyToAll;
        // No new collision may be shown after the permanent-deletion question is canceled.
        const unsigned int expectedCollisions = compareBoth               ? (scenario.skipWithApplyToAll ? 2u : 4u)
                                                : recycleRefused          ? 2u
                                                : scenario.parallelCancel ? collisionsBeforeCancel
                                                                          : 1u + (repeatOneShotPrompt ? 1u : 0u) + (scenario.differentDates ? 1u : 0u);
        const bool prompts = answersOffered.load(std::memory_order_acquire) && questionShape.load(std::memory_order_acquire) &&
                             questionAnswers.load(std::memory_order_acquire) == expectedQuestions &&
                             collisionAnswers.load(std::memory_order_acquire) == expectedCollisions && task._perf.consentPromptCount == expectedQuestions &&
                             task._perf.conflictPromptCount == expectedCollisions;
        const bool matches = prompts && outcome;
        AppendLog(std::format(L"Delete source without a Recycle Bin {}: execute=0x{:08X} final=0x{:08X} collisions={} questions={} consents={} offered={} "
                              L"questionShape={} intervened={} grants={} alreadyThere={} removed={} retained={} skipped={} failed={} passed={}",
                              scenario.name,
                              static_cast<unsigned long>(executeHr),
                              static_cast<unsigned long>(finalHr),
                              collisionAnswers.load(std::memory_order_acquire),
                              questionAnswers.load(std::memory_order_acquire),
                              static_cast<uint64_t>(task._perf.consentPromptCount),
                              answersOffered.load(std::memory_order_acquire),
                              questionShape.load(std::memory_order_acquire),
                              intervened.load(std::memory_order_acquire),
                              grantCount,
                              summary.alreadyThereSourceRemovedCount,
                              summary.removedSourceCount,
                              summary.retainedSourceCount,
                              summary.skippedItemCount,
                              summary.failedItemCount,
                              matches));
        passed = matches && passed;
    }
    return passed;
}

[[nodiscard]] bool ShowsCollectionLimit(const FolderWindow::FileOperationState::Task::ConflictPromptState& prompt) noexcept
{
    FileOperations::ConflictPromptTextFacts facts{};
    facts.operation          = FILESYSTEM_COPY;
    facts.bucket             = static_cast<uint8_t>(prompt.bucket);
    facts.status             = prompt.status;
    facts.consentNote        = prompt.consentNote;
    facts.remainingQuestions = prompt.remainingQuestions;
    const auto text          = FileOperations::BuildConflictPromptQuestion(facts);
    const auto notice        = LoadStringResource(nullptr, IDS_FILEOPS_COLLECTION_LIMIT);
    return ! notice.empty() && text.find(notice) != std::wstring::npos && text.find(notice) == text.rfind(notice);
}

// Measure three routes on fresh directory pairs. The inline Native sample is
// the same admission path with collection disabled for just that task.
[[nodiscard]] bool RunLocalFolderCopyRouteComparison(FolderWindow::FileOperationState& fileOperations,
                                                     const wil::com_ptr<IFileSystem>& local,
                                                     const std::filesystem::path& testRoot,
                                                     const std::filesystem::path& smbTestRoot = {}) noexcept
{
    const bool smb          = ! smbTestRoot.empty();
    const bool measureScale = ! smb && GetEnvVarTrimmed(L"REDSALAMANDER_FILEOPS_MEASURE_LOCAL_COLLECTION_SCALE") == L"1";
    if (! smb && ! measureScale && GetEnvVarTrimmed(L"REDSALAMANDER_FILEOPS_COMPARE_LOCAL_FOLDER_ROUTES") != L"1")
        return true;

    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    using Pane   = FolderWindow::Pane;
    using Clock  = std::chrono::steady_clock;
    enum class Route
    {
        InlineNative,
        CollectedNative,
        Bridge
    };
    const auto root = testRoot / L"local-folder-route-pairs";
    wil::com_ptr<IFileSystemIO> io;
    if (! local || ! local.try_query_to(io.put()) || fileOperations.HasActiveOperations() || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup        = wil::scope_exit([&]() noexcept
    {
        if (! fileOperations.HasActiveOperations())
            static_cast<void>(SelfTest::RemoveAll(root));
    });
    const bool autoDismiss    = fileOperations.GetAutoDismissSuccess();
    const bool verify         = g_settings.fileOperations && g_settings.fileOperations->verifyAfterCopy;
    const auto restoreOptions = wil::scope_exit([&]() noexcept
    {
        if (verify && g_settings.fileOperations)
            g_settings.fileOperations->verifyAfterCopy = true;
        if (autoDismiss)
            fileOperations.SetAutoDismissSuccess(true);
    });
    if (autoDismiss)
        fileOperations.SetAutoDismissSuccess(false);
    if (verify)
        g_settings.fileOperations->verifyAfterCopy = false;

    const auto name     = [](size_t index) { return std::format(L"leaf-{:04}.txt", index); };
    const auto incoming = [](size_t index) { return std::format("incoming {:04} {}", index, std::string(240u, 's')); };
    const auto existing = [](size_t index) { return std::format("existing {:04}", index); };
    size_t sample       = 0u;
    const auto fileTime = []() noexcept
    {
        FILETIME time{};
        GetSystemTimePreciseAsFileTime(&time);
        return (static_cast<uint64_t>(time.dwHighDateTime) << 32u) | time.dwLowDateTime;
    };
    const auto runSample = [&](Route route, bool reverse, size_t fileCount, size_t collisions) noexcept
    {
        const bool bridge          = route == Route::Bridge;
        const bool inlineNative    = route == Route::InlineNative;
        const auto label           = bridge ? L"Bridge" : inlineNative ? L"inline Native" : L"collected Native";
        const auto caseRoot        = root / std::to_wstring(++sample);
        const auto source          = caseRoot / L"incoming" / L"folder";
        const auto destinationRoot = caseRoot / L"outgoing";
        const auto destination     = destinationRoot / source.filename();
        const auto operationRoot   = smb ? smbTestRoot / root.filename() / caseRoot.filename() : caseRoot;
        const auto operationSource = operationRoot / L"incoming" / source.filename();
        const auto operationTarget = operationRoot / destinationRoot.filename();
        if (! RecreateEmptyDirectory(source) || ! RecreateEmptyDirectory(destination))
            return false;
        for (size_t index = 0u; index < fileCount; ++index)
        {
            if (! WriteFileTextFsIo(io, source / name(index), incoming(index)) ||
                (index < collisions && ! WriteFileTextFsIo(io, destination / name(index), existing(index))))
                return false;
        }

        const auto comparison                   = std::make_shared<FileOpsLocalFolderComparisonForSelfTest>();
        comparison->source                      = operationSource;
        comparison->destination                 = operationTarget / source.filename();
        comparison->requestBridge               = bridge;
        comparison->disableNativeCopyCollection = inlineNative;
        std::shared_ptr<FileOpsLocalFolderComparisonForSelfTest> empty;
        auto& comparisonSlot = g_fileOpsLocalFolderComparisonForSelfTest;
        if (! comparisonSlot.compare_exchange_strong(empty, comparison, std::memory_order_acq_rel))
            return false;
        const auto clearComparison   = wil::scope_exit([&]() noexcept { comparisonSlot.store(nullptr, std::memory_order_release); });
        uint64_t taskId              = 0u;
        const auto retire            = wil::scope_exit([&]() noexcept
        {
            if (taskId != 0u && CancelOutstandingSelfTestOperations(&fileOperations))
            {
                fileOperations.DismissCompletedTask(taskId);
                fileOperations.DebugRemoveDiagnosticsForTask(taskId);
            }
        });
        const uint64_t startFileTime = smb ? fileTime() : 0u;
        const auto started           = Clock::now();
        const HRESULT admission      = fileOperations.AdmitOperation(FILESYSTEM_COPY,
                                                                     Pane::Left,
                                                                     Pane::Right,
                                                                     local,
                                                                     {operationSource},
                                                                     operationTarget,
                                                                     FILESYSTEM_FLAG_RECURSIVE,
                                                                     false,
                                                                     0u,
                                                                     State::ExecutionMode::PerItem,
                                                                     false,
                                                                     nullptr,
                                                                     &taskId);
        if (admission != S_OK || taskId == 0u)
            return false;

        uint64_t generation        = 0u;
        size_t questions           = 0u;
        size_t readyBeforeQuestion = 0u;
        bool promptOk              = true;

        const auto firstIndependentPath = destination / name(collisions);
        std::optional<uint64_t> firstIndependentUs;
        std::optional<uint64_t> firstQuestionUs;
        std::optional<State::CompletedTaskSummary> summary;
        const auto done = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            if (measureScale && ! firstIndependentUs && GetFileAttributesW(firstIndependentPath.c_str()) != INVALID_FILE_ATTRIBUTES)
                firstIndependentUs = Debug::Perf::ElapsedUs(started);
            auto* const task  = fileOperations.FindTask(taskId);
            const auto prompt = TryGetConflictPromptCopy(task);
            if (task && prompt && prompt->buttonsPublishable && prompt->generation != generation)
            {
                generation    = prompt->generation;
                Action answer = Action::Cancel;
                if (++questions == 1u && collisions != 0u)
                {
                    if (measureScale || smb)
                        firstQuestionUs = Debug::Perf::ElapsedUs(started);
                    std::error_code error;
                    for (size_t index = collisions; index < fileCount; ++index)
                    {
                        readyBeforeQuestion += std::filesystem::exists(destination / name(index), error) ? 1u : 0u;
                        if (error)
                            break;
                    }
                    promptOk = ! error && prompt->applyToAllEligible && PromptHasAction(*prompt, Action::Skip) &&
                               (! smb || (std::filesystem::path(prompt->sourcePath).parent_path() == operationSource &&
                                          std::filesystem::path(prompt->destinationPath).parent_path() == comparison->destination)) &&
                               (inlineNative ? prompt->remainingQuestions == 0u
                                             : prompt->remainingQuestions == collisions && readyBeforeQuestion == fileCount - collisions) &&
                               (bridge || (task->_debugNativeDeferredCopyCount.load(std::memory_order_acquire) == (inlineNative ? 0u : collisions) &&
                                           task->_bridgeSourceDirectoryEnumerationCount.load(std::memory_order_acquire) == 0u &&
                                           task->_perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 0u));
                    if (promptOk)
                        answer = Action::Skip;
                }
                else
                    promptOk = false;
                if (! task->SubmitConflictDecision(generation, answer, answer == Action::Skip))
                {
                    promptOk = false;
                    task->RequestCancel();
                }
            }
            if (fileOperations.HasActiveOperations())
                return false;
            std::vector<State::CompletedTaskSummary> completed;
            fileOperations.CollectCompletedTasks(completed);
            const auto found = std::ranges::find(completed, taskId, &State::CompletedTaskSummary::taskId);
            if (found == completed.end())
                return false;
            summary = std::move(*found);
            return true;
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(90)), .operationName = L"paired Local folder Copy"});
        const auto wallUs          = std::chrono::duration_cast<std::chrono::microseconds>(Clock::now() - started).count();
        const uint64_t endFileTime = smb ? fileTime() : 0u;
        if (! done.conditionMet || ! summary || ! comparison->measured.load(std::memory_order_acquire))
        {
            AppendLog(
                std::format(L"Local folder Copy did not finish or match the qualified pair: sample={}, route={}, {}", sample, label, done.timeoutDiagnostic));
            return false;
        }

        const auto diskMatches = [&](const std::filesystem::path& directory, bool sourceSide) noexcept
        {
            std::error_code error;
            size_t entries = 0u;
            for (std::filesystem::directory_iterator entry(directory, error), end; ! error && entry != end; entry.increment(error))
                ++entries;
            if (error || entries != fileCount)
                return false;
            std::string bytes;
            for (size_t index = 0u; index < fileCount; ++index)
                if (! ReadFileTextFsIo(io, directory / name(index), bytes) || bytes != (! sourceSide && index < collisions ? existing(index) : incoming(index)))
                    return false;
            return true;
        };
        const bool disk              = diskMatches(source, true) && diskMatches(destination, false);
        const auto expectedCopies    = fileCount - collisions;
        const auto expectedStages    = bridge ? expectedCopies : 0u;
        const bool scaleObservations = ! measureScale || (firstIndependentUs.has_value() && firstQuestionUs.has_value());
        const bool passed = scaleObservations && promptOk && questions == (collisions == 0u ? 0u : 1u) && comparison->usedBridge == bridge &&
                            comparison->bridgeStageCreates == expectedStages && comparison->bridgePublications == expectedStages && disk &&
                            summary->resultHr == (collisions == 0u ? S_OK : S_FALSE) && summary->completedWorkItemCount == expectedCopies &&
                            summary->skippedWorkItemCount == collisions && summary->failedWorkItemCount == 0u && summary->indeterminateWorkItemCount == 0u;
        AppendLog(std::format(
            L"Local folder Copy pair: task={}, sample={}, reverse={}, route={}, files={}, collisions={}, wallUs={}, executionUs={}, "
            L"workerBudget={}, bridgeStageCreates={}, bridgePublications={}, questions={}, readyBeforeQuestion={}, copied={}, skipped={}, hr=0x{:08X}, "
            L"disk={}, passed={}.",
            taskId,
            sample,
            reverse,
            label,
            fileCount,
            collisions,
            wallUs,
            comparison->executionUs,
            comparison->concurrency,
            comparison->bridgeStageCreates,
            comparison->bridgePublications,
            questions,
            readyBeforeQuestion,
            summary->completedWorkItemCount,
            summary->skippedWorkItemCount,
            static_cast<unsigned long>(summary->resultHr),
            disk,
            passed));
        if (measureScale)
            AppendLog(std::format(L"Local collection scale: files={}, collisions={}, firstObservedIndependentUs={}, firstQuestionUs={}, wallUs={}",
                                  fileCount,
                                  collisions,
                                  firstIndependentUs.value_or(0u),
                                  firstQuestionUs.value_or(0u),
                                  wallUs));
        if (smb)
            AppendLog(std::format(L"SMB Native collection sample: sample={};route={};reverse={};files={};collisions={};pid={};"
                                  L"startFileTime={};endFileTime={};firstQuestionUs={};wallUs={};executionUs={};readyBeforeQuestion={};passed={}",
                                  sample,
                                  label,
                                  reverse,
                                  fileCount,
                                  collisions,
                                  GetCurrentProcessId(),
                                  startFileTime,
                                  endFileTime,
                                  firstQuestionUs.value_or(0u),
                                  wallUs,
                                  comparison->executionUs,
                                  readyBeforeQuestion,
                                  passed));
        return passed;
    };
    // Each run owns a fresh folder. Keep the other measurements after an assertion failure,
    // but never start another sample while the previous task is still running.
    bool passedAll = true;
    if (measureScale)
    {
        for (const size_t fileCount : {1'000u, 10'000u})
        {
            if (fileOperations.HasActiveOperations())
                return false;
            passedAll = runSample(Route::CollectedNative, false, fileCount, 100u) && passedAll;
        }
        return passedAll;
    }
    for (const size_t collisions : {0u, 10u})
    {
        for (const bool reverse : {false, true})
        {
            auto routes = std::array{Route::InlineNative, Route::CollectedNative, Route::Bridge};
            if (reverse)
                std::ranges::reverse(routes);
            for (const auto route : routes)
            {
                if (smb && route == Route::Bridge)
                    continue;
                if (fileOperations.HasActiveOperations())
                    return false;
                passedAll = runSample(route, reverse, smb ? 128u : 512u, collisions) && passedAll;
            }
        }
    }
    return passedAll;
}

[[nodiscard]] bool RunCollectedCopyShapeChecks(FolderWindow::FileOperationState& fileOperations,
                                               const wil::com_ptr<IFileSystem>& local,
                                               const std::filesystem::path& testRoot) noexcept
{
    using State                         = FolderWindow::FileOperationState;
    using Action                        = State::Task::ConflictAction;
    using Clock                         = std::chrono::steady_clock;
    const bool large                    = GetEnvVarTrimmed(L"REDSALAMANDER_FILEOPS_COLLECTED_10K") == L"1";
    const size_t ordinaryCount          = large ? 10'000u : 30u;
    constexpr std::string_view original = "keep this occupant";
    const auto name                     = [](size_t index) { return std::format(L"leaf-{:05}.bin", index); };
    const auto payload                  = [](size_t index) { return std::format("incoming-{:05}", index); };
    wil::com_ptr<IFileSystemIO> io;
    if (! local || ! local.try_query_to(io.put()))
        return false;
    const FileOperations::QualifiedEndpoint endpoint{
        .pluginId                 = L"builtin/file-system",
        .instanceId               = L"host/default",
        .profileId                = L"local",
        .rootId                   = L"local-test-volume",
        .pathIdentity             = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
        .verificationHostReadback = true,
        .cancellationRouteClass   = FileOperations::CancellationRouteClass::Bounded,
    };
    struct Shape
    {
        bool folder;
        bool verify;
        bool limit;
        bool move                  = false;
        unsigned int nativeWorkers = 0u;
        Action firstAction         = Action::Skip;
        bool concurrentConsent     = false;
        bool changeDestination     = false;
    };
    const auto providerInfo = local.try_query<IInformations>();
    std::string savedConfiguration;
    const uint32_t savedTransferLimit = FileOperations::GetSharedParallelTransferLimit();
    bool configuredNative             = false;
    const auto restoreNative          = wil::scope_exit([&]() noexcept
    {
        if (configuredNative)
        {
            SetSelfTestSharedTransferLimit(savedTransferLimit);
            if (! SetPluginConfiguration(providerInfo.get(), savedConfiguration))
                AppendLog(L"Collected folder Copy could not restore Local worker settings.");
        }
    });
    for (const auto& [folder, verify, limit, move, nativeWorkers, firstAction, concurrentConsent, changeDestination] :
         std::array{Shape{true, false, false},
                    Shape{true, true, false},
                    Shape{false, false, false},
                    Shape{false, true, false},
                    Shape{false, false, true},
                    Shape{false, true, true},
                    Shape{false, false, false, true},
                    Shape{false, true, false, true},
                    Shape{false, false, false, true, 0u, Action::Skip, false, true},
                    Shape{true, false, false, false, 1u},
                    Shape{true, false, false, false, 4u},
                    Shape{true, false, true, false, 1u},
                    Shape{true, false, true, false, 4u},
                    Shape{true, false, true, false, 4u, Action::Skip, true},
                    Shape{true, false, false, false, 4u, Action::KeepBoth},
                    Shape{true, false, false, false, 1u, Action::Cancel}})
    {
        const bool nativeFolder = nativeWorkers != 0u;
        if (nativeFolder)
        {
            if (! configuredNative && (! providerInfo || ! BackupPluginConfiguration(providerInfo.get(), savedConfiguration)))
                return false;
            configuredNative         = true;
            const auto configuration = std::format(R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":{}}})json", nativeWorkers);
            if (! SetPluginConfiguration(providerInfo.get(), configuration))
                return false;
            SetSelfTestSharedTransferLimit(nativeWorkers);
        }
        // With only occupied names, the first answer must leave every pair intact.
        // Both serial routes must settle 513 regular Skips before a read-only collision.
        // Cancel there on Native Copy and require all prior Skips to survive.
        const bool cancelLast         = limit && nativeWorkers == 1u;
        const bool serialLimit        = limit && (verify || cancelLast);
        const bool secondQuestion     = serialLimit || changeDestination || firstAction == Action::KeepBoth;
        const size_t count            = serialLimit                                                            ? 514u
                                        : concurrentConsent                                                    ? 513u
                                        : limit                                                                ? (nativeFolder ? 2'000u : 513u)
                                        : move && (! large || changeDestination)                               ? 300u
                                        : nativeFolder && (nativeWorkers == 1u || firstAction != Action::Skip) ? 30u
                                                                                                               : ordinaryCount;
        const size_t collisions       = limit ? count : 10u;
        const size_t expectedDeferred = nativeFolder && limit ? 512u : collisions;
        const bool mixedNative        = ! folder && ! verify && ! move;
        const auto root               = testRoot / std::format(L"collector-{}-{}-{}-{}-{}-{}{}",
                                                               folder,
                                                               verify,
                                                               limit,
                                                               move,
                                                               nativeWorkers,
                                                               static_cast<unsigned>(firstAction),
                                                               concurrentConsent   ? L"-consent"
                                                               : changeDestination ? L"-changed-destination"
                                                                                   : L"");
        const auto source             = root / L"src" / L"batch";
        const auto target             = root / L"dst" / L"batch";
        const auto destinationRoot    = folder ? target.parent_path() : target;
        const auto cleanup            = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
        if (! RecreateEmptyDirectory(source) || ! RecreateEmptyDirectory(target))
            return false;

        FileOperations::TransferPlan transfer{};
        transfer.intent                         = move ? FileOperations::TransferIntent::Move : FileOperations::TransferIntent::Copy;
        transfer.strategy                       = move ? FileOperations::OperationStrategy::Managed : FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.destination.providerFolderPath = destinationRoot.native();
        transfer.options.verifyAfterCopy        = verify;
        State::Task task(fileOperations);
        task._operation             = move ? FILESYSTEM_MOVE : FILESYSTEM_COPY;
        task._executionMode         = State::ExecutionMode::PerItem;
        task._flags                 = FILESYSTEM_FLAG_RECURSIVE;
        task._fileSystem            = local;
        task._sourcePluginId        = endpoint.pluginId;
        task._sourcePluginShortId   = L"file";
        task._sourceInstanceContext = endpoint.instanceId;
        task._perItemMaxConcurrency = 4u;
        if (concurrentConsent)
        {
            task._debugNativeCapConsentGate.store(1u, std::memory_order_relaxed);
            task._debugNativeCapDrainGate.store(1u, std::memory_order_relaxed);
        }
        const auto addSelectedRoot = [&](const std::filesystem::path& path, DWORD attributes)
        {
            task._sourcePaths.push_back(path);
            task._sourcePathAttributesHint.push_back(attributes);
            transfer.selectedItems.push_back({.providerPath = path.native()});
        };
        if (folder)
            addSelectedRoot(source, FILE_ATTRIBUTE_DIRECTORY);
        for (size_t i = 0u; i < count; ++i)
        {
            const auto leaf = name(i);
            if (! WriteFileTextFsIo(io, source / leaf, payload(i)) || (i < collisions && ! WriteFileTextFsIo(io, target / leaf, original)))
                return false;
            if (! folder)
                addSelectedRoot(source / leaf, FILE_ATTRIBUTE_NORMAL);
        }
        auto lastOccupant = target / name(count - 1u);
        if (cancelLast)
        {
            // ReFS need not list names lexically. Ask the same Local provider for its last source.
            wil::com_ptr<IFilesInformation> listing;
            unsigned long listed = 0u;
            FileInfo* entry      = nullptr;
            if (FAILED(local->ReadDirectoryInfo(source.c_str(), listing.put())) || ! listing || FAILED(listing->GetCount(&listed)) || listed != count ||
                FAILED(listing->Get(listed - 1u, &entry)) || ! entry || entry->FileNameSize % sizeof(wchar_t) != 0u)
                return false;
            const std::filesystem::path leaf(std::wstring_view(entry->FileName, entry->FileNameSize / sizeof(wchar_t)));
            if (leaf.empty() || leaf.has_parent_path() || leaf == L"." || leaf == L"..")
                return false;
            lastOccupant = target / leaf;
        }
        if (serialLimit && ! SetFileAttributesW(lastOccupant.c_str(), FILE_ATTRIBUTE_READONLY))
            return false;
        const auto restoreLast = wil::scope_exit([&]() noexcept
        {
            if (serialLimit)
                static_cast<void>(SetFileAttributesW(lastOccupant.c_str(), FILE_ATTRIBUTE_NORMAL));
        });
        const auto plans       = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = folder && ! nativeFolder ? local : wil::com_ptr<IFileSystem>{},
                                        .folder          = destinationRoot,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto releaseDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        std::optional<size_t> keptBothIndex;
        std::filesystem::path keptBoth;
        constexpr size_t changedIndex = 1u;
        const auto changedPath        = target / name(changedIndex);
        const auto successor          = root / L"successor.bin";
        const auto parked             = root / L"original-occupant.bin";
        const std::string replacement(original.size(), 'r');
        bool swapped               = false;
        const auto swapDestination = [&]() noexcept
        {
            std::error_code ec;
            const auto time = std::filesystem::last_write_time(changedPath, ec);
            if (ec || ! WriteFileTextFsIo(io, successor, replacement))
                return false;
            std::filesystem::last_write_time(successor, time, ec);
            if (ec || ! MoveFileExW(MakeExtendedPathForSelfTest(changedPath).c_str(), MakeExtendedPathForSelfTest(parked).c_str(), 0u) ||
                ! MoveFileExW(MakeExtendedPathForSelfTest(successor).c_str(), MakeExtendedPathForSelfTest(changedPath).c_str(), 0u))
                return false;
            return std::filesystem::last_write_time(changedPath, ec) == time && ! ec && ! std::filesystem::equivalent(changedPath, parked, ec) && ! ec;
        };
        const auto matches = [&](bool checkSource) noexcept
        {
            std::string bytes;
            for (size_t i = 0u; i < count; ++i)
            {
                const auto leaf                 = name(i);
                const auto incoming             = payload(i);
                const std::string_view expected = swapped && i == changedIndex ? std::string_view(replacement)
                                                  : i < collisions             ? original
                                                                               : std::string_view(incoming);
                if (! ReadFileTextFsIo(io, target / leaf, bytes) || bytes != expected)
                    return false;
                if (move && i >= collisions)
                {
                    if (GetFileAttributesW((source / leaf).c_str()) != INVALID_FILE_ATTRIBUTES || GetLastError() != ERROR_FILE_NOT_FOUND)
                        return false;
                }
                else if ((checkSource || move) && (! ReadFileTextFsIo(io, source / leaf, bytes) || bytes != incoming))
                    return false;
            }
            std::error_code ec;
            size_t names = 0u;
            for (std::filesystem::directory_iterator it(target, ec), end; ! ec && it != end; it.increment(ec))
                ++names;
            return ! ec && names == count + (keptBothIndex ? 1u : 0u) && (! swapped || (ReadFileTextFsIo(io, parked, bytes) && bytes == original)) &&
                   (! keptBothIndex || (ReadFileTextFsIo(io, keptBoth, bytes) && bytes == payload(*keptBothIndex)));
        };
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;
        // Direct execution bypasses the worker's per-source file-work scope setup.
        task.BeginDiscovery();
        bool ready                              = false;
        unsigned int questions                  = 0u;
        unsigned long settledBeforeNextQuestion = 0u;
        HRESULT execution                       = E_PENDING;
        Clock::time_point started;
        Clock::time_point firstQuestion;
        Clock::time_point answered;
        const auto checkConcurrentConsent = [&]() noexcept
        {
            const auto waitFor = [](auto&& predicate, std::wstring_view description) noexcept
            {
                const auto result = RedSalamander::TestSupport::PumpMessagesUntil(
                    predicate, {.timeout = SelfTest::Scale(std::chrono::seconds(10)), .operationName = description});
                if (! result.conditionMet)
                    AppendLog(result.timeoutDiagnostic);
                return result.conditionMet;
            };
            const auto release = [](std::atomic<unsigned int>& gate, unsigned int step) noexcept
            {
                gate.store(step, std::memory_order_release);
                gate.notify_all();
            };
            HRESULT consentStatus = E_PENDING;
            Action consentAction  = Action::None;
            std::atomic<bool> consentDone{false};
            std::jthread contender;
            const auto finish       = wil::scope_exit([&]() noexcept
            {
                task.RequestCancel();
                release(task._debugNativeCapConsentGate, 5u);
                release(task._debugNativeCapDrainGate, 5u);
            });
            const auto drainStage   = [&]() noexcept { return task._debugNativeCapDrainGate.load(std::memory_order_acquire); };
            const auto consentStage = [&]() noexcept { return task._debugNativeCapConsentGate.load(std::memory_order_acquire); };
            if (! waitFor([&]() noexcept { return drainStage() == 2u; }, L"native cap drain reservation"))
                return false;

            // Native ReportIssue callbacks serialize. Hydration consent from another worker enters the arbiter directly.
            contender = std::jthread([&]() noexcept
            {
                consentStatus = task.DebugRequestDeferredConsentForSelfTest(
                    FileOperations::DeferredConsentRisk::PlaceholderHydration, false, true, 1u, true, 1u, 0u, &consentAction);
                consentDone.store(true, std::memory_order_release);
            });
            if (! waitFor([&]() noexcept { return consentStage() == 2u; }, L"contending hydration consent at arbiter"))
                return false;
            release(task._debugNativeCapConsentGate, 3u);
            if (! waitFor([&]() noexcept { return consentStage() >= 4u; }, L"contending hydration evaluates reservation") || consentStage() != 4u ||
                TryGetConflictPromptCopy(&task) || consentDone.load(std::memory_order_acquire))
                return false;

            release(task._debugNativeCapDrainGate, 3u);
            if (! waitFor([&]() noexcept { return drainStage() == 4u; }, L"bounded native cap drain finishes without an answer"))
                return false;
            settledBeforeNextQuestion = task._debugNativeCapSkipsAtRelease.load(std::memory_order_acquire);
            if (settledBeforeNextQuestion != 512u)
                return false;
            std::optional<State::Task::ConflictPromptState> consent;
            const auto consentReady = [&]() noexcept
            {
                consent = TryGetConflictPromptCopy(&task);
                return consent && consent->buttonsPublishable;
            };
            if (! waitFor(consentReady, L"hydration consent after cap settlement") || consent->bucket != State::Task::ConflictBucket::PlaceholderHydration ||
                ! consent->deferredConsent || ! PromptHasAction(*consent, Action::Cancel))
                return false;
            ++questions;
            answered = Clock::now();
            return task.SubmitConflictDecision(consent->generation, Action::Cancel, false) &&
                   waitFor([&]() noexcept { return consentDone.load(std::memory_order_acquire); }, L"hydration cancellation receipt") &&
                   consentStatus == HRESULT_FROM_WIN32(ERROR_CANCELLED) && consentAction == Action::Cancel;
        };
        {
            started = Clock::now();
            const std::jthread answer([&](std::stop_token stop) noexcept
            {
                const auto deadline = GetTickCount64() + SelfTest::ScaleTimeout(large ? 600'000u : 60'000u);
                uint64_t generation = 0u;
                while (! stop.stop_requested() && GetTickCount64() < deadline)
                {
                    const auto prompt = TryGetConflictPromptCopy(&task);
                    if (! prompt || ! prompt->buttonsPublishable || prompt->metadataLoading || prompt->generation == generation)
                    {
                        Sleep(5u);
                        continue;
                    }
                    generation = prompt->generation;
                    ++questions;
                    if (questions == 1u)
                    {
                        firstQuestion                  = Clock::now();
                        const bool limitShown          = ShowsCollectionLimit(*prompt);
                        const size_t expectedRemaining = limit ? 0u : collisions;
                        const bool hasSkip             = PromptHasAction(*prompt, Action::Skip);
                        const bool hasDiscard          = PromptHasAction(*prompt, Action::DiscardSource);
                        const bool hasMatchingNames    = PromptHasAction(*prompt, Action::DiscardSourceMatchingNames);
                        const bool otherRemovalRule =
                            PromptHasAction(*prompt, Action::DiscardSourceSmaller) || PromptHasAction(*prompt, Action::DiscardSourceLarger) ||
                            PromptHasAction(*prompt, Action::DiscardSourceOlder) || PromptHasAction(*prompt, Action::DiscardSourceNewer) ||
                            PromptHasAction(*prompt, Action::DiscardSourceSameSize) || PromptHasAction(*prompt, Action::DiscardSourceSameSizeAndDate);
                        const bool hasFirstAction = PromptHasAction(*prompt, firstAction);
                        const auto stages         = task._perf.bridgeStageCreateCount.load(std::memory_order_acquire);
                        const auto published      = task._perf.bridgePublicationCount.load(std::memory_order_acquire);
                        const auto deferred       = task._debugNativeDeferredCopyCount.load(std::memory_order_acquire);
                        const auto listings       = task._bridgeSourceDirectoryEnumerationCount.load(std::memory_order_acquire);
                        const bool overflow       = task._liveOutputIndexOverflowed.load(std::memory_order_acquire);
                        const bool disk           = matches(false);
                        ready = limitShown == limit && prompt->remainingQuestions == expectedRemaining && prompt->applyToAllEligible && hasSkip &&
                                (! move || (hasDiscard && hasMatchingNames && ! otherRemovalRule && overflow && published == count - collisions)) &&
                                (! mixedNative || stages == 0u) && disk;
                        if (nativeFolder)
                        {
                            ready = ready && deferred == expectedDeferred && stages == 0u && listings == 0u && hasFirstAction;
                            if (ready && firstAction == Action::KeepBoth)
                            {
                                const std::filesystem::path asked(prompt->destinationPath);
                                for (size_t i = 0u; i < collisions; ++i)
                                {
                                    if (asked != target / name(i))
                                        continue;
                                    keptBothIndex = i;
                                    keptBoth      = target / (asked.stem().native() + L" (2)" + asked.extension().native());
                                    break;
                                }
                                ready = keptBothIndex.has_value();
                            }
                        }
                        if (changeDestination && ready)
                        {
                            swapped = prompt->destinationPath == (target / name(0u)).native() && swapDestination();
                            ready   = swapped;
                        }
                        if (! ready)
                            AppendLog(std::format(
                                L"First collected question rejected: folder={} move={} Verify={} workers={} files={} bucket={} limit={}/{} "
                                L"remaining={}/{} applyToAll={} Skip={} DiscardSource={} DiscardSourceMatchingNames={} otherRemovalRule={} firstAction={}/{} "
                                L"overflow={} published={}/{} stages={} deferred={}/{} listings={} disk={} swapRequired={} swapped={} target='{}'.",
                                folder,
                                move,
                                verify,
                                nativeWorkers,
                                count,
                                static_cast<unsigned int>(prompt->bucket),
                                limitShown,
                                limit,
                                prompt->remainingQuestions,
                                expectedRemaining,
                                prompt->applyToAllEligible,
                                hasSkip,
                                hasDiscard,
                                hasMatchingNames,
                                otherRemovalRule,
                                static_cast<unsigned int>(firstAction),
                                hasFirstAction,
                                overflow,
                                published,
                                count - collisions,
                                stages,
                                deferred,
                                expectedDeferred,
                                listings,
                                disk,
                                changeDestination,
                                swapped,
                                prompt->destinationPath));
                    }
                    else if (changeDestination && questions == 2u)
                    {
                        const bool hasMatchingNames = PromptHasAction(*prompt, Action::DiscardSourceMatchingNames);
                        ready = ready && prompt->bucket == State::Task::ConflictBucket::RegularFileExists && prompt->destinationPath == changedPath.native() &&
                                prompt->sourcePath == (source / name(changedIndex)).native() && prompt->remainingQuestions == collisions - 1u &&
                                PromptHasAction(*prompt, Action::Skip) && ! hasMatchingNames && matches(false);
                        AppendLog(std::format(L"Changed destination after ledger overflow: matching-name action={} target='{}' expected='{}' passed={}.",
                                              hasMatchingNames,
                                              prompt->destinationPath,
                                              changedPath.native(),
                                              ready));
                    }
                    else if (serialLimit && questions == 2u)
                    {
                        settledBeforeNextQuestion = cancelLast ? task._debugNativeSettledSkips.load(std::memory_order_acquire)
                                                               : task._perItemCompletedItems.load(std::memory_order_acquire);
                        ready = ready && settledBeforeNextQuestion == 513u && prompt->bucket == State::Task::ConflictBucket::ReadOnlyRegularFileExists &&
                                prompt->destinationPath == lastOccupant.native() && ! ShowsCollectionLimit(*prompt) && PromptHasAction(*prompt, Action::Skip);
                    }
                    else if (nativeFolder && firstAction == Action::KeepBoth && questions == 2u)
                    {
                        ready = ready && prompt->remainingQuestions == collisions - 1u && prompt->applyToAllEligible &&
                                PromptHasAction(*prompt, Action::Skip) && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u &&
                                matches(false);
                    }
                    const bool accept   = ready && (questions == 1u || (secondQuestion && questions == 2u));
                    const Action action = ! accept || (cancelLast && questions == 2u) ? Action::Cancel : questions == 1u ? firstAction : Action::Skip;
                    answered            = Clock::now();
                    const bool apply    = changeDestination ? questions == 2u : ! serialLimit || questions == 1u;
                    if (! task.SubmitConflictDecision(generation, action, accept && action == Action::Skip && apply))
                    {
                        ready = false;
                        task.RequestCancel();
                        return;
                    }
                    if (concurrentConsent && questions == 1u && accept)
                    {
                        ready = checkConcurrentConsent();
                        return;
                    }
                }
                if (! stop.stop_requested())
                    task.RequestCancel();
            });
            execution = task.ExecuteOperation();
        }
        task.CloseDiscovery();
        const HRESULT result = task.FinalizeTypedItemResults(execution);
        const auto finished  = Clock::now();
        task._resultHr.store(result, std::memory_order_release);
        const auto summary          = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        const bool nativeSiblings   = ! mixedNative || std::ranges::all_of(task._sourceItemResultBuilders.begin() + static_cast<std::ptrdiff_t>(collisions),
                                                                           task._sourceItemResultBuilders.end(),
                                                                           [](const auto& builder) noexcept
        {
            const auto& item = builder.terminal;
            return item && item->completion == FileOperations::ItemCompletion::Completed && item->publication == FileOperations::PublicationState::Published &&
                   item->verification == FileOperations::VerificationState::NotRequested && item->walkedOutcomes && item->walkedOutcomes->selectedFile &&
                   item->walkedOutcomes->completed == 1u && item->walkedOutcomes->skipped == 0u && item->walkedOutcomes->failed == 0u &&
                   item->walkedOutcomes->indeterminate == 0u;
        });
        const auto stages           = task._perf.bridgeStageCreateCount.load(std::memory_order_acquire);
        const bool readback         = matches(true);
        const DWORD lastAttributes  = serialLimit ? GetFileAttributesW(lastOccupant.c_str()) : 0u;
        const bool lastIntact       = ! serialLimit || (lastAttributes != INVALID_FILE_ATTRIBUTES && (lastAttributes & FILE_ATTRIBUTE_READONLY) != 0u);
        const bool cancelNative     = cancelLast || concurrentConsent || (nativeFolder && firstAction == Action::Cancel);
        const size_t expectedSkips  = cancelLast ? 513u : cancelNative ? 0u : collisions - (keptBothIndex ? 1u : 0u);
        const size_t expectedReplay = keptBothIndex ? 1u : 0u;
        const auto& rootResult      = task._sourceItemResultBuilders.front().terminal;
        const bool nativeAccounting =
            ! nativeFolder ||
            (task._perItemMaxConcurrencyBudget == nativeWorkers && task._debugNativeDeferredCopyCount.load() == expectedDeferred && stages == expectedReplay &&
             task._perf.bridgePublicationCount.load() == expectedReplay && task._bridgeSourceDirectoryEnumerationCount.load() == 0u &&
             task._discoveryGrowthAfterCloseCount.load() == 0u && task._discoveredFileCount.load() == count && task._discoveredDirectoryCount.load() == 1u &&
             task._discoveredTotalBytes.load() == count * payload(0u).size() && task._fileWorkPublishedFiles == count - collisions + expectedReplay &&
             rootResult && rootResult->publication == (limit ? FileOperations::PublicationState::NotPublished : FileOperations::PublicationState::Published) &&
             rootResult->sourceDisposition == FileOperations::SourceDisposition::Retained && rootResult->walkedOutcomes &&
             ! rootResult->walkedOutcomes->selectedFile && (! cancelNative || rootResult->completion == FileOperations::ItemCompletion::Canceled) &&
             result == (cancelNative ? HRESULT_FROM_WIN32(ERROR_CANCELLED) : S_FALSE) && summary.warningCount == 0u && summary.errorCount == 0u);
        const bool skippedExactly =
            concurrentConsent ? summary.skippedWorkItemCount >= 512u && summary.skippedWorkItemCount <= 513u : summary.skippedWorkItemCount == expectedSkips;
        const bool passed = questions == ((secondQuestion || concurrentConsent) ? 2u : 1u) && ready && lastIntact && skippedExactly &&
                            summary.failedWorkItemCount == 0u && summary.indeterminateWorkItemCount == 0u &&
                            summary.completedWorkItemCount == count - collisions + expectedReplay &&
                            (cancelNative ? summary.stoppedByUser : summary.quietUserChoice) && nativeSiblings && nativeAccounting &&
                            (! mixedNative || stages == 0u) && (! move || stages == count - collisions) && readback;
        const auto micros = [](auto elapsed) { return std::chrono::duration_cast<std::chrono::microseconds>(elapsed).count(); };
        AppendLog(std::format(
            L"{} collection folder={} Verify={} mixedNative={} nativeWorkers={} firstAction={} concurrentConsent={} files={} questions={} completed={} "
            L"skipped={} hr=0x{:08X} untilQuestionUs={} afterAnswerUs={} settledBeforeNextQuestion={} passed={}.",
            move ? L"Managed Move" : L"Copy",
            folder,
            verify,
            mixedNative,
            nativeWorkers,
            static_cast<unsigned>(firstAction),
            concurrentConsent,
            count,
            questions,
            summary.completedWorkItemCount,
            summary.skippedWorkItemCount,
            static_cast<unsigned long>(result),
            questions ? micros(firstQuestion - started) : 0,
            questions ? micros(finished - answered) : 0,
            settledBeforeNextQuestion,
            passed));
        if (! passed)
        {
            if (nativeFolder)
                AppendLog(std::format(L"Native folder coverage: valid accounting={}, budget={}, deferred={}, bridge publications={}, bridge listings={}, "
                                      L"files={}, directories={}, bytes={}, late discovery={}, published files={}",
                                      nativeAccounting,
                                      task._perItemMaxConcurrencyBudget,
                                      task._debugNativeDeferredCopyCount.load(),
                                      task._perf.bridgePublicationCount.load(),
                                      task._bridgeSourceDirectoryEnumerationCount.load(),
                                      task._discoveredFileCount.load(),
                                      task._discoveredDirectoryCount.load(),
                                      task._discoveredTotalBytes.load(),
                                      task._discoveryGrowthAfterCloseCount.load(),
                                      task._fileWorkPublishedFiles));
            AppendLog(
                std::format(L"Copy collection shape assertions: ready={}, native receipts={}, bridge stages={}, readback={}, quiet={}, failed={}, unknown={}",
                            ready,
                            nativeSiblings,
                            stages,
                            readback,
                            summary.quietUserChoice,
                            summary.failedWorkItemCount,
                            summary.indeterminateWorkItemCount));
            return false;
        }
    }
    return true;
}

[[nodiscard]] bool RunNativeFolderCopySkipReceiptsSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                           const wil::com_ptr<IFileSystem>& local,
                                                           const std::filesystem::path& testRoot) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    using Bucket = State::Task::ConflictBucket;
    wil::com_ptr<IFileSystemIO> io;
    std::string savedConfiguration;
    const auto providerInfo = local ? local.try_query<IInformations>() : wil::com_ptr<IInformations>{};
    if (! providerInfo || ! local.try_query_to(io.put()) || ! BackupPluginConfiguration(providerInfo.get(), savedConfiguration))
        return false;
    const auto savedLimit = FileOperations::GetSharedParallelTransferLimit();
    const auto restore    = wil::scope_exit([&]() noexcept
    {
        SetSelfTestSharedTransferLimit(savedLimit);
        if (! SetPluginConfiguration(providerInfo.get(), savedConfiguration))
            AppendLog(L"Native folder Skip receipt checks could not restore Local worker settings.");
    });
    const FileOperations::QualifiedEndpoint endpoint{
        .pluginId                 = L"builtin/file-system",
        .instanceId               = L"host/default",
        .profileId                = L"local",
        .rootId                   = L"local-test-volume",
        .pathIdentity             = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
        .verificationHostReadback = true,
        .cancellationRouteClass   = FileOperations::CancellationRouteClass::Bounded,
    };
    const auto holds = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string actual;
        return ReadFileTextFsIo(io, path, actual) && actual == expected;
    };
    constexpr std::array siblings{std::pair{L"first.bin", "first sibling payload"}, std::pair{L"second.bin", "second sibling payload"}};
    constexpr std::wstring_view blocked     = L"blocked-folder";
    constexpr std::wstring_view occupied    = L"occupied.bin";
    constexpr std::string_view blockedBytes = "the destination file blocking the source directory";
    constexpr std::string_view hiddenBytes  = "hidden source file under the skipped directory";
    constexpr std::string_view newBytes     = "incoming regular file to skip";
    constexpr std::string_view oldBytes     = "existing regular file to preserve";

    bool allPassed = true;
    for (const unsigned int workers : {1u, 4u})
    {
        const auto configuration = std::format(R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":{}}})json", workers);
        if (! SetPluginConfiguration(providerInfo.get(), configuration))
            return false;
        SetSelfTestSharedTransferLimit(workers);
        for (const bool skipRegular : {false, true})
        {
            const auto root        = testRoot / std::format(L"native-folder-skip-{}-{}", workers, skipRegular);
            const auto source      = root / L"src" / L"batch";
            const auto destination = root / L"dst" / L"batch";
            const auto hidden      = source / blocked / L"hidden.bin";
            const auto cleanup     = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
            if (! RecreateEmptyDirectory(hidden.parent_path()) || ! RecreateEmptyDirectory(destination) || ! WriteFileTextFsIo(io, hidden, hiddenBytes) ||
                SetFileAttributesW(hidden.c_str(), FILE_ATTRIBUTE_HIDDEN) == FALSE || ! WriteFileTextFsIo(io, destination / blocked, blockedBytes))
                return false;
            for (const auto& [leaf, contents] : siblings)
            {
                if (! WriteFileTextFsIo(io, source / leaf, contents))
                    return false;
            }
            if (skipRegular && (! WriteFileTextFsIo(io, source / occupied, newBytes) || ! WriteFileTextFsIo(io, destination / occupied, oldBytes)))
                return false;

            FileOperations::TransferPlan transfer{};
            transfer.intent                         = FileOperations::TransferIntent::Copy;
            transfer.strategy                       = FileOperations::OperationStrategy::Copy;
            transfer.sourceEndpoint                 = endpoint;
            transfer.destinationEndpoint            = endpoint;
            transfer.destination.providerFolderPath = destination.parent_path().native();
            transfer.selectedItems.push_back({.providerPath = source.native()});
            const auto plans = std::make_shared<const FileOperations::FileOperationPlanGroup>(
                FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
            State::Task task(fileOperations);
            task._operation                = FILESYSTEM_COPY;
            task._executionMode            = State::ExecutionMode::PerItem;
            task._flags                    = FILESYSTEM_FLAG_RECURSIVE;
            task._fileSystem               = local;
            task._sourcePluginId           = endpoint.pluginId;
            task._sourcePluginShortId      = L"file";
            task._sourceInstanceContext    = endpoint.instanceId;
            task._sourcePaths              = {source};
            task._sourcePathAttributesHint = {FILE_ATTRIBUTE_DIRECTORY};
            task._perItemMaxConcurrency    = workers;
            task.InitializeAdmissionInputs(
                plans, {.folder = destination.parent_path(), .pluginId = endpoint.pluginId, .pluginShortId = L"file", .instanceContext = endpoint.instanceId});
            task.InitializeSourceItemResultBuilders();
            const auto releaseDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
            if (FAILED(task.PrepareMutationInterlockScopes()))
                return false;
            task.BeginDiscovery();
            bool skippedFolder = false;
            bool skippedFile   = false;
            size_t questions   = 0u;
            std::wstring unexpected;
            HRESULT execution = E_PENDING;
            {
                const std::jthread answer([&](std::stop_token stop) noexcept
                {
                    const auto deadline = GetTickCount64() + SelfTest::ScaleTimeout(15'000u);
                    uint64_t generation = 0u;
                    while (! stop.stop_requested() && GetTickCount64() < deadline)
                    {
                        const auto prompt = TryGetConflictPromptCopy(&task);
                        if (! prompt || ! prompt->buttonsPublishable || prompt->generation == generation)
                        {
                            Sleep(5u);
                            continue;
                        }
                        generation = prompt->generation;
                        ++questions;
                        const bool folderQuestion = ! skippedFolder && prompt->bucket == Bucket::TypeMismatch &&
                                                    prompt->sourcePath == (source / blocked).native() &&
                                                    prompt->destinationPath == (destination / blocked).native();
                        const bool fileQuestion   = skipRegular && ! skippedFile && prompt->bucket == Bucket::RegularFileExists &&
                                                    prompt->sourcePath == (source / occupied).native() &&
                                                    prompt->destinationPath == (destination / occupied).native();
                        if ((! folderQuestion && ! fileQuestion) || ! PromptHasAction(*prompt, Action::Skip) ||
                            ! task.SubmitConflictDecision(generation, Action::Skip, false))
                        {
                            unexpected = std::format(
                                L"bucket {} from '{}' to '{}'", static_cast<unsigned int>(prompt->bucket), prompt->sourcePath, prompt->destinationPath);
                            task.RequestCancel();
                            return;
                        }
                        skippedFolder |= folderQuestion;
                        skippedFile |= fileQuestion;
                    }
                    if (! stop.stop_requested())
                        task.RequestCancel();
                });
                execution = task.ExecuteOperation();
            }
            task.CloseDiscovery();
            const HRESULT result = task.FinalizeTypedItemResults(execution);
            task._resultHr.store(result, std::memory_order_release);
            const auto summary           = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
            const auto& receipt          = task._sourceItemResultBuilders.front().terminal;
            const size_t expectedSkips   = skipRegular ? 2u : 1u;
            const bool native            = task._perItemMaxConcurrencyBudget == workers && task._bridgeSourceDirectoryEnumerationCount.load() == 0u &&
                                           task._perf.bridgeStageCreateCount.load() == 0u && task._fileWorkPublishedFiles == siblings.size();
            const bool typed             = receipt && receipt->publication == FileOperations::PublicationState::Published &&
                                           receipt->sourceDisposition == FileOperations::SourceDisposition::Retained && receipt->walkedOutcomes &&
                                           receipt->walkedOutcomes->completed == siblings.size() && receipt->walkedOutcomes->skipped == expectedSkips &&
                                           receipt->walkedOutcomes->failed == 0u && receipt->walkedOutcomes->indeterminate == 0u;
            const DWORD hiddenAttributes = GetFileAttributesW(hidden.c_str());
            const bool disk   = holds(hidden, hiddenBytes) && hiddenAttributes != INVALID_FILE_ATTRIBUTES && (hiddenAttributes & FILE_ATTRIBUTE_HIDDEN) != 0u &&
                                holds(destination / blocked, blockedBytes) && std::ranges::all_of(siblings, [&](const auto& sibling) noexcept {
                return holds(source / sibling.first, sibling.second) && holds(destination / sibling.first, sibling.second);
            }) && (! skipRegular || (holds(source / occupied, newBytes) && holds(destination / occupied, oldBytes)));
            const bool passed = result == S_FALSE && native && typed && disk && questions == expectedSkips && skippedFolder && skippedFile == skipRegular &&
                                summary.completedWorkItemCount == siblings.size() && summary.skippedWorkItemCount == expectedSkips &&
                                summary.failedWorkItemCount == 0u && summary.indeterminateWorkItemCount == 0u && summary.warningCount == 0u &&
                                summary.errorCount == 0u && summary.quietUserChoice;
            AppendLog(std::format(L"Native folder Copy Skip receipts: workers={} regularSkip={} questions={} completed={} skipped={} failed={} warnings={} "
                                  L"status=0x{:08X} native={} typed={} disk={} unexpected='{}' passed={}.",
                                  workers,
                                  skipRegular,
                                  questions,
                                  summary.completedWorkItemCount,
                                  summary.skippedWorkItemCount,
                                  summary.failedWorkItemCount,
                                  summary.warningCount,
                                  static_cast<unsigned long>(result),
                                  native,
                                  typed,
                                  disk,
                                  unexpected,
                                  passed));
            allPassed = passed && allPassed;
        }
    }
    return allPassed;
}

[[nodiscard]] bool RunCollectedSelectedBridgeCopySelfTest(FolderWindow::FileOperationState& fileOperations,
                                                          const wil::com_ptr<IFileSystem>& localFileSystem,
                                                          const std::filesystem::path& testRoot) noexcept
{
    using State        = FolderWindow::FileOperationState;
    using Action       = State::Task::ConflictAction;
    using Completion   = FileOperations::ItemCompletion;
    using Publication  = FileOperations::PublicationState;
    using Verification = FileOperations::VerificationState;
    const auto root    = testRoot / L"collected-selected-files";
    wil::com_ptr<IFileSystemIO> io;
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const FileOperations::QualifiedEndpoint endpoint{
        .pluginId                 = L"builtin/file-system",
        .instanceId               = L"host/default",
        .profileId                = L"local",
        .rootId                   = L"local-test-volume",
        .pathIdentity             = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
        .verificationHostReadback = true,
        .cancellationRouteClass   = FileOperations::CancellationRouteClass::Bounded,
    };
    constexpr std::array leaves{L"first.txt", L"second.txt", L"independent-a.txt", L"independent-b.txt"};
    constexpr std::array<std::string_view, 4u> incoming{"first source", "second original source", "independent payload A", "independent payload B"};
    constexpr std::string_view original = "original destination";
    const auto holds                    = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };

    struct Scenario final
    {
        bool verify;
        bool cancel;
        bool move                  = false;
        bool replaceDuringQuestion = false;
        bool stopAfterPublication  = false;
    };
    for (const auto& [verify, cancel, move, replaceDuringQuestion, stopAfterPublication] : {Scenario{false, false},
                                                                                            Scenario{false, true},
                                                                                            Scenario{true, false},
                                                                                            Scenario{true, true},
                                                                                            Scenario{false, false, true},
                                                                                            Scenario{false, true, true},
                                                                                            Scenario{true, false, true},
                                                                                            Scenario{true, true, true},
                                                                                            Scenario{true, false, true, true},
                                                                                            Scenario{false, false, false, true},
                                                                                            Scenario{false, false, true, false, true},
                                                                                            Scenario{true, false, true, false, true}})
    {
        const auto caseRoot =
            root / std::format(L"verify-{}-cancel-{}-move-{}-swap-{}-stop-{}", verify, cancel, move, replaceDuringQuestion, stopAfterPublication);
        const auto parked = caseRoot / L"parked.bin";
        const std::string replacement(original.size(), 'r');
        const auto source      = caseRoot / L"source";
        const auto destination = caseRoot / L"destination";
        if (! RecreateEmptyDirectory(source) || ! RecreateEmptyDirectory(destination) || ! WriteFileTextFsIo(io, destination / leaves[0], original) ||
            ! WriteFileTextFsIo(io, destination / leaves[1], original))
            return false;

        FileOperations::TransferPlan transfer{};
        transfer.intent                         = move ? FileOperations::TransferIntent::Move : FileOperations::TransferIntent::Copy;
        transfer.strategy                       = move ? FileOperations::OperationStrategy::Managed : FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.destination.providerFolderPath = destination.native();
        transfer.options.verifyAfterCopy        = verify;
        State::Task task(fileOperations);
        task._operation             = move ? FILESYSTEM_MOVE : FILESYSTEM_COPY;
        task._executionMode         = State::ExecutionMode::PerItem;
        task._fileSystem            = localFileSystem;
        task._sourcePluginId        = endpoint.pluginId;
        task._sourcePluginShortId   = L"file";
        task._sourceInstanceContext = endpoint.instanceId;
        task._perItemMaxConcurrency = 4u;
        for (const auto* leaf : leaves)
        {
            const auto path = source / leaf;
            if (! WriteFileTextFsIo(io, path, incoming[task._sourcePaths.size()]))
                return false;
            task._sourcePaths.push_back(path);
            task._sourcePathAttributesHint.push_back(FILE_ATTRIBUTE_NORMAL);
            transfer.selectedItems.push_back({.providerPath = path.native()});
        }
        const auto plans = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        task.InitializeAdmissionInputs(
            plans, {.folder = destination, .pluginId = endpoint.pluginId, .pluginShortId = L"file", .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto removeDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;
        // Direct execution bypasses the worker's per-source file-work scope setup.
        task.BeginDiscovery();

        const auto siblingReceiptValid = [verify, move](const auto& item) noexcept
        {
            if (! item || item->completion != Completion::Completed || item->publication != Publication::Published ||
                item->sourceDisposition != (move ? FileOperations::SourceDisposition::Removed : FileOperations::SourceDisposition::Retained))
                return false;
            if (move)
                return item->strategy == FileOperations::OperationStrategy::Managed && ! item->walkedOutcomes &&
                       item->verification == (verify ? Verification::Verified : Verification::NotRequested);
            if (verify)
                return item->verification == Verification::Verified && ! item->walkedOutcomes;
            return item->verification == Verification::NotRequested && item->walkedOutcomes && item->walkedOutcomes->selectedFile &&
                   item->walkedOutcomes->completed == 1u && item->walkedOutcomes->skipped == 0u && item->walkedOutcomes->failed == 0u &&
                   item->walkedOutcomes->indeterminate == 0u;
        };
        const size_t siblingStages = (verify || move) ? 2u : 0u;
        unsigned int questions     = 0u;
        bool promptOk              = true;
        bool stoppedAtPublication  = false;
        HRESULT execution          = E_PENDING;
        {
            const std::jthread answer([&](std::stop_token stop) noexcept
            {
                auto& publicationGate     = FolderWindowFileOperationsStateInternal::g_fileOpsLiveOutputPublishedPausePoint;
                bool publicationGateArmed = false;
                const auto releaseGate    = wil::scope_exit([&]() noexcept
                {
                    if (publicationGateArmed)
                        publicationGate.Release();
                });
                uint64_t answered         = 0u;
                const ULONGLONG deadline  = GetTickCount64() + SelfTest::ScaleTimeout(30'000u);
                while (! stop.stop_requested() && GetTickCount64() < deadline)
                {
                    if (publicationGateArmed && publicationGate.HasEntered())
                    {
                        stoppedAtPublication = ! publicationGate.HasTimedOut();
                        task.RequestCancel();
                        return;
                    }
                    const auto prompt = TryGetConflictPromptCopy(&task);
                    if (prompt && prompt->buttonsPublishable && ! prompt->metadataLoading && prompt->generation != answered)
                    {
                        Action action = Action::Cancel;
                        if (questions == 0u)
                        {
                            std::scoped_lock lock(task._sourceItemStatusMutex);
                            const auto& builders         = task._sourceItemResultBuilders;
                            const bool expectedSource    = std::filesystem::path(prompt->sourcePath) == source / leaves[0];
                            const auto stages            = task._perf.bridgeStageCreateCount.load(std::memory_order_acquire);
                            const bool collisionsPending = ! builders[0].terminal && ! builders[1].terminal;
                            const bool firstSibling      = siblingReceiptValid(builders[2].terminal);
                            const bool secondSibling     = siblingReceiptValid(builders[3].terminal);
                            promptOk =
                                prompt->remainingQuestions == 2u && expectedSource && stages == siblingStages && collisionsPending && firstSibling &&
                                secondSibling &&
                                (! move || (PromptHasAction(*prompt, Action::DiscardSource) && PromptHasAction(*prompt, Action::DiscardSourceMatchingNames)));
                            if (! promptOk)
                            {
                                AppendLog(std::format(L"Selected Copy first prompt: remaining={}, expected source={}, stages={}/{}, collisions pending={}, "
                                                      L"sibling receipts={}/{}",
                                                      prompt->remainingQuestions,
                                                      expectedSource,
                                                      stages,
                                                      siblingStages,
                                                      collisionsPending,
                                                      firstSibling,
                                                      secondSibling));
                            }
                            if (promptOk && ! cancel)
                                action = Action::KeepBoth;
                        }
                        else if (questions == 1u && ! cancel && ! stopAfterPublication)
                        {
                            promptOk = prompt->remainingQuestions == 1u && std::filesystem::path(prompt->sourcePath) == source / leaves[1];
                            if (promptOk && replaceDuringQuestion)
                            {
                                const auto path = destination / leaves[1];
                                std::error_code ec;
                                const auto timestamp = std::filesystem::last_write_time(path, ec);
                                promptOk             = ! ec && MoveFileExW(path.c_str(), parked.c_str(), 0u) && WriteFileTextFsIo(io, path, replacement);
                                if (promptOk)
                                {
                                    std::filesystem::last_write_time(path, timestamp, ec);
                                    promptOk = ! ec && holds(path, replacement) && holds(parked, original);
                                }
                            }
                            if (promptOk)
                                action = replaceDuringQuestion ? Action::Overwrite : Action::Skip;
                        }
                        else
                            promptOk = false;

                        if (! PromptHasAction(*prompt, action))
                        {
                            promptOk = false;
                            action   = Action::Cancel;
                        }
                        if (stopAfterPublication && questions == 0u && action == Action::KeepBoth)
                        {
                            // Both siblings have settled. Arm before replay can publish Keep Both.
                            if (publicationGate.enabled.load(std::memory_order_acquire) || publicationGate.activeWaiters.load(std::memory_order_acquire) != 0u)
                            {
                                promptOk = false;
                                action   = Action::Cancel;
                            }
                            else
                            {
                                publicationGate.Set(true);
                                publicationGateArmed = true;
                            }
                        }
                        if (! task.SubmitConflictDecision(prompt->generation, action, false))
                        {
                            task.RequestCancel();
                            break;
                        }
                        answered = prompt->generation;
                        ++questions;
                    }
                    Sleep(2u);
                }
                if (! stop.stop_requested())
                    task.RequestCancel();
            });
            execution = task.ExecuteOperation();
        }
        task.CloseDiscovery();

        const HRESULT finalHr = task.FinalizeTypedItemResults(execution);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto& builders = task._sourceItemResultBuilders;
        const auto& first    = builders[0].terminal;
        const auto& second   = builders[1].terminal;
        bool passed          = promptOk && first && second && holds(destination / leaves[0], original) &&
                               holds(destination / leaves[1], replaceDuringQuestion ? std::string_view(replacement) : original) &&
                               holds(destination / leaves[2], incoming[2]) && holds(destination / leaves[3], incoming[3]) &&
                               (stopAfterPublication || ! first->walkedOutcomes) && ! second->walkedOutcomes && siblingReceiptValid(builders[2].terminal) &&
                               siblingReceiptValid(builders[3].terminal) &&
                               task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == siblingStages + (cancel ? 0u : 1u);
        if (cancel)
        {
            const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
            // Two different selected roots finished before Cancel. Preserve the aggregate
            // while checking the actual user-visible reason and both counts.
            passed = passed && questions == 1u && finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && summary.stoppedByUser && summary.warningCount == 0u &&
                     summary.errorCount == 0u && summary.completedWorkItemCount == 2u && summary.skippedWorkItemCount == 0u &&
                     summary.resultSummary ==
                         FormatStringResource(nullptr, move ? IDS_FMT_FILEOPS_RESULT_CANCELED_MOVED : IDS_FMT_FILEOPS_RESULT_CANCELED_COPIED, 2u, 2u) &&
                     first->completion == Completion::Canceled && first->publication == Publication::NotPublished &&
                     first->status == HRESULT_FROM_WIN32(ERROR_CANCELLED) && first->sourceDisposition == FileOperations::SourceDisposition::Retained &&
                     second->completion == Completion::Canceled && second->sourceDisposition == FileOperations::SourceDisposition::Retained &&
                     second->status == HRESULT_FROM_WIN32(ERROR_CANCELLED) && second->publication == Publication::NotAttempted &&
                     ! std::filesystem::exists(destination / L"first (2).txt");
        }
        else if (stopAfterPublication)
        {
            const auto summary  = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
            const auto keptBoth = destination / L"first (2).txt";
            passed = passed && stoppedAtPublication && questions == 1u && finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && summary.errorCount == 0u &&
                     summary.completedWorkItemCount == 2u && summary.skippedWorkItemCount == 0u && first->completion == Completion::Canceled &&
                     first->status == HRESULT_FROM_WIN32(ERROR_CANCELLED) && first->publication == Publication::Published &&
                     first->sourceDisposition == FileOperations::SourceDisposition::Retained && first->finalDestinationPath == keptBoth.native() &&
                     holds(keptBoth, incoming[0]) && second->completion == Completion::Canceled && second->status == HRESULT_FROM_WIN32(ERROR_CANCELLED) &&
                     second->publication == Publication::NotAttempted && second->sourceDisposition == FileOperations::SourceDisposition::Retained;
            if (verify)
            {
                passed = passed && first->verification == Verification::Canceled && ! first->walkedOutcomes && summary.verificationCanceledItemCount == 1u &&
                         summary.verifiedItemCount == 2u && summary.warningCount != 0u && summary.copiedSourceRetainedWorkItemCount == 0u &&
                         summary.resultSummary == LoadStringResource(nullptr, IDS_FILEOPS_RESULT_VERIFICATION_CANCELED);
            }
            else
            {
                const auto join = [](std::wstring_view firstClause, std::wstring_view secondClause)
                { return FormatEmbeddedStringResource(nullptr, IDS_FMT_FILEOPS_TERMINAL_FACT_JOIN, firstClause, secondClause); };
                const auto caption =
                    join(join(join(LoadStringResource(nullptr, IDS_FILEOPS_RESULT_STOPPED), FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_MOVED, 2u)),
                              FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_KEPT, 1u)),
                         FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_REMAINING, 1u));
                passed = passed && summary.stoppedByUser && summary.warningCount == 0u && summary.copiedSourceRetainedWorkItemCount == 1u &&
                         summary.resultSummary == caption && first->verification == Verification::NotRequested && first->walkedOutcomes &&
                         first->walkedOutcomes->selectedFile && first->walkedOutcomes->completed == 0u && first->walkedOutcomes->copiedSourceRetained == 1u &&
                         first->walkedOutcomes->intentionalSourceRetained == 0u;
            }
            if (! passed)
                AppendLog(std::format(L"Late Stop result='{}', verified={}, verification canceled={}, warnings={}, kept={}",
                                      summary.resultSummary,
                                      summary.verifiedItemCount,
                                      summary.verificationCanceledItemCount,
                                      summary.warningCount,
                                      summary.copiedSourceRetainedWorkItemCount));
        }
        else
        {
            const auto keptBoth = destination / L"first (2).txt";
            passed              = passed && questions == 2u && first->completion == Completion::Completed && first->publication == Publication::Published &&
                                  first->verification == (verify ? Verification::Verified : Verification::NotRequested) &&
                                  first->finalDestinationPath == keptBoth.native() && holds(keptBoth, incoming[0]);
            if (replaceDuringQuestion)
                passed = passed && holds(parked, original) && finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && second->completion == Completion::Failed &&
                         second->status == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) && second->publication == Publication::NotPublished &&
                         second->sourceDisposition == FileOperations::SourceDisposition::Retained;
            else
            {
                const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
                passed = passed && finalHr == S_FALSE && second->completion == Completion::Skipped && second->publication == Publication::NotPublished &&
                         second->sourceDisposition == FileOperations::SourceDisposition::Retained && second->status == S_FALSE && summary.quietUserChoice &&
                         summary.completedWorkItemCount == 3u && summary.skippedWorkItemCount == 1u && summary.copiedSourceRetainedWorkItemCount == 0u &&
                         summary.warningCount == 0u && summary.errorCount == 0u;
            }
        }
        const auto missing = [&](size_t index) noexcept
        { return GetFileAttributesW((source / leaves[index]).c_str()) == INVALID_FILE_ATTRIBUTES && GetLastError() == ERROR_FILE_NOT_FOUND; };
        passed = passed && holds(source / leaves[1], incoming[1]) &&
                 ((cancel || stopAfterPublication || ! move) ? holds(source / leaves[0], incoming[0]) : missing(0u)) &&
                 (move ? missing(2u) && missing(3u) : holds(source / leaves[2], incoming[2]) && holds(source / leaves[3], incoming[3]));
        if (passed && move && ! cancel && ! stopAfterPublication)
            passed = first->sourceDisposition == FileOperations::SourceDisposition::Removed &&
                     second->sourceDisposition == FileOperations::SourceDisposition::Retained;
        AppendLog(
            std::format(L"Collected selected {}: Verify={}, cancel={}, swapped={}, stopped at publication={}/{}, status=0x{:08X}, questions={}, passed={}.",
                        move ? L"Managed Move" : L"Copy",
                        verify,
                        cancel,
                        replaceDuringQuestion,
                        stoppedAtPublication,
                        stopAfterPublication,
                        static_cast<unsigned long>(finalHr),
                        questions,
                        passed));
        if (! passed)
        {
            for (size_t i = 0u; i < builders.size(); ++i)
            {
                if (const auto& result = builders[i].terminal)
                    AppendLog(std::format(L"Selected item {} completion={} publication={} source={} verification={} hr=0x{:08X} stages={}",
                                          i,
                                          static_cast<unsigned int>(result->completion),
                                          static_cast<unsigned int>(result->publication),
                                          static_cast<unsigned int>(result->sourceDisposition),
                                          static_cast<unsigned int>(result->verification),
                                          static_cast<unsigned long>(result->status),
                                          task._perf.bridgeStageCreateCount.load(std::memory_order_acquire)));
            }
            return false;
        }
    }
    return true;
}

[[nodiscard]] bool RunCollectedCopyDestinationHaltSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                           const wil::com_ptr<IFileSystem>& local,
                                                           const std::filesystem::path& testRoot) noexcept
{
    using State       = FolderWindow::FileOperationState;
    using Action      = State::Task::ConflictAction;
    using Completion  = FileOperations::ItemCompletion;
    using Publication = FileOperations::PublicationState;
    const auto root   = testRoot / L"collected-destination-halt";
    wil::com_ptr<IFileSystemIO> io;
    if (! local || ! local.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const FileOperations::QualifiedEndpoint endpoint{
        .pluginId                 = L"builtin/file-system",
        .instanceId               = L"host/default",
        .profileId                = L"local",
        .rootId                   = L"local-test-volume",
        .pathIdentity             = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
        .verificationHostReadback = true,
        .cancellationRouteClass   = FileOperations::CancellationRouteClass::Bounded,
    };
    constexpr std::array leaves{L"first.txt", L"second.txt", L"independent.txt"};
    constexpr std::array<std::string_view, 3u> incoming{"incoming first", "incoming second", "independent data"};
    constexpr std::array<std::string_view, 2u> original{"occupant one", "occupant two"};
    constexpr HRESULT diskFull   = HRESULT_FROM_WIN32(ERROR_DISK_FULL);
    constexpr HRESULT changed    = HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    constexpr HRESULT canceled   = HRESULT_FROM_WIN32(ERROR_CANCELLED);
    constexpr HRESULT incomplete = HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE);
    auto& nextWriteFailure       = FolderWindowFileOperationsStateInternal::g_fileOpsBridgeNextWriteFailure;
    const auto holds             = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };
    enum class RetryOutcome : uint8_t
    {
        FullAgain,
        Recovered,
        ChangedDestination,
        ChangedSource,
        AbortRetained,
        AbortUnknown,
        AbortShortReply,
        AbortSoftSuccess,
        AbortContradictory,
        Cancel,
    };
    struct Scenario final
    {
        std::wstring_view name;
        bool folder;
        RetryOutcome outcome;
    };
    constexpr std::array scenarios{
        Scenario{L"folder-full-again", true, RetryOutcome::FullAgain},
        Scenario{L"selection-full-again", false, RetryOutcome::FullAgain},
        Scenario{L"folder-recovered", true, RetryOutcome::Recovered},
        Scenario{L"selection-recovered", false, RetryOutcome::Recovered},
        Scenario{L"folder-changed-destination", true, RetryOutcome::ChangedDestination},
        Scenario{L"folder-changed-source", true, RetryOutcome::ChangedSource},
        Scenario{L"folder-abort-retained", true, RetryOutcome::AbortRetained},
        Scenario{L"selection-abort-unknown", false, RetryOutcome::AbortUnknown},
        Scenario{L"folder-abort-short-reply", true, RetryOutcome::AbortShortReply},
        Scenario{L"selection-abort-soft-success", false, RetryOutcome::AbortSoftSuccess},
        Scenario{L"folder-abort-contradictory", true, RetryOutcome::AbortContradictory},
        Scenario{L"folder-cancel", true, RetryOutcome::Cancel},
    };
    uint64_t caseIndex = 0u;
    for (const Scenario& scenario : scenarios)
    {
        const bool folder          = scenario.folder;
        const auto caseRoot        = root / scenario.name;
        const auto source          = caseRoot / L"source" / L"payload";
        const auto destination     = caseRoot / L"destination" / L"payload";
        const auto destinationRoot = folder ? destination.parent_path() : destination;
        const auto successor       = caseRoot / L"replacement.txt";
        const auto parked          = caseRoot / L"parked-original.txt";
        const bool changedTarget   = scenario.outcome == RetryOutcome::ChangedDestination;
        const bool changedSource   = scenario.outcome == RetryOutcome::ChangedSource;
        const bool changedPair     = changedTarget || changedSource;
        const bool abortRetained   = scenario.outcome == RetryOutcome::AbortRetained;
        const bool abortUnknown    = scenario.outcome == RetryOutcome::AbortUnknown || scenario.outcome == RetryOutcome::AbortShortReply ||
                                     scenario.outcome == RetryOutcome::AbortSoftSuccess || scenario.outcome == RetryOutcome::AbortContradictory;
        const bool unprovedAbort   = abortRetained || abortUnknown;
        if (! RecreateEmptyDirectory(source) || ! RecreateEmptyDirectory(destination))
            return false;
        for (size_t i = 0u; i < leaves.size(); ++i)
        {
            if (! WriteFileTextFsIo(io, source / leaves[i], incoming[i]) ||
                (i < original.size() && ! WriteFileTextFsIo(io, destination / leaves[i], original[i])))
                return false;
        }
        std::wstring retainedLeaf;
        const auto hasExactDestination = [&](std::string_view first, std::string_view second, bool retainedStage = false) noexcept
        {
            std::error_code error;
            size_t entries = 0u;
            size_t stages  = 0u;
            for (std::filesystem::directory_iterator entry(destination, error), end; ! error && entry != end; entry.increment(error))
            {
                ++entries;
                if (entry->path().extension() == L".rs-tmp" && std::filesystem::is_regular_file(entry->symlink_status(error)))
                {
                    if (retainedStage)
                        retainedLeaf = entry->path().filename().native();
                    ++stages;
                }
            }
            return ! error && entries == leaves.size() + (retainedStage ? 1u : 0u) && stages == (retainedStage ? 1u : 0u) &&
                   holds(destination / leaves[0], first) && holds(destination / leaves[1], second) && holds(destination / leaves[2], incoming[2]);
        };
        std::string successorBytes;
        const auto replaceWithSameSizeAndTime = [&](const std::filesystem::path& path, std::string_view before) noexcept
        {
            std::error_code error;
            const auto time = std::filesystem::last_write_time(path, error);
            if (error || ! holds(path, before))
                return false;
            successorBytes.assign(before.size(), 'r');
            if (! WriteFileTextFsIo(io, successor, successorBytes))
                return false;
            std::filesystem::last_write_time(successor, time, error);
            if (error || ! MoveFileExW(MakeExtendedPathForSelfTest(path).c_str(), MakeExtendedPathForSelfTest(parked).c_str(), 0) ||
                ! MoveFileExW(MakeExtendedPathForSelfTest(successor).c_str(), MakeExtendedPathForSelfTest(path).c_str(), 0))
                return false;
            return std::filesystem::last_write_time(path, error) == time && ! error && holds(parked, before) && holds(path, successorBytes);
        };

        FileOperations::TransferPlan transfer{};
        transfer.intent                         = FileOperations::TransferIntent::Copy;
        transfer.strategy                       = FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.destination.providerFolderPath = destinationRoot.native();
        transfer.options.verifyAfterCopy        = ! folder;
        State::Task task(fileOperations);
        task._taskId         = 0x7E57'B608'0000'0000ull + caseIndex++;
        task._operation      = FILESYSTEM_COPY;
        task._executionMode  = State::ExecutionMode::PerItem;
        task._flags          = folder ? FILESYSTEM_FLAG_RECURSIVE : static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR);
        task._fileSystem     = local;
        task._sourcePluginId = endpoint.pluginId;
        task._sourcePluginShortId   = L"file";
        task._sourceInstanceContext = endpoint.instanceId;
        if (unprovedAbort)
        {
            // None of these replies proves removal of the real private stage.
            State::Task::DebugStageAbortReply reply{E_ACCESSDENIED, {sizeof(FileSystemConditionalMutationResult), FALSE, TRUE, abortRetained ? TRUE : FALSE}};
            if (scenario.outcome == RetryOutcome::AbortShortReply)
                reply = {S_OK, {sizeof(uint32_t), TRUE, FALSE, TRUE}};
            else if (scenario.outcome == RetryOutcome::AbortSoftSuccess)
                reply = {S_FALSE, {sizeof(FileSystemConditionalMutationResult), TRUE, FALSE, TRUE}};
            else if (scenario.outcome == RetryOutcome::AbortContradictory)
                reply = {S_OK, {sizeof(FileSystemConditionalMutationResult), TRUE, TRUE, TRUE}};
            task._debugStageAbortReply = reply;
        }
        const auto addRoot = [&](const std::filesystem::path& path, DWORD attributes) noexcept
        {
            task._sourcePaths.push_back(path);
            task._sourcePathAttributesHint.push_back(attributes);
            transfer.selectedItems.push_back({.providerPath = path.native()});
        };
        if (folder)
            addRoot(source, FILE_ATTRIBUTE_DIRECTORY);
        else
        {
            for (const auto* leaf : leaves)
                addRoot(source / leaf, FILE_ATTRIBUTE_NORMAL);
        }

        const auto plans = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = folder ? local : wil::com_ptr<IFileSystem>{},
                                        .folder          = destinationRoot,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto releaseDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        const auto resetWriteFailure  = wil::scope_exit([&]() noexcept { nextWriteFailure.store(S_OK, std::memory_order_release); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;
        task.BeginDiscovery();
        bool overwriteReady     = false;
        bool retryReady         = false;
        bool successorPublished = false;
        size_t questions        = 0u;
        size_t failed           = 0u;
        HRESULT execution       = E_PENDING;
        {
            const std::jthread answer([&](std::stop_token stop) noexcept
            {
                uint64_t generation      = 0u;
                const ULONGLONG deadline = GetTickCount64() + SelfTest::ScaleTimeout(30'000u);
                while (! stop.stop_requested() && GetTickCount64() < deadline)
                {
                    if (const auto prompt = TryGetConflictPromptCopy(&task); prompt && prompt->buttonsPublishable && prompt->generation != generation)
                    {
                        generation    = prompt->generation;
                        Action action = Action::Cancel;
                        if (++questions == 1u)
                        {
                            failed         = std::filesystem::path(prompt->sourcePath) == source / leaves[0] ? 0u : 1u;
                            overwriteReady = std::filesystem::path(prompt->sourcePath) == source / leaves[failed] &&
                                             std::filesystem::path(prompt->destinationPath) == destination / leaves[failed] &&
                                             prompt->remainingQuestions == 2u && prompt->applyToAllEligible && PromptHasAction(*prompt, Action::Overwrite) &&
                                             task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u &&
                                             hasExactDestination(original[0], original[1]);
                            if (overwriteReady)
                            {
                                nextWriteFailure.store(diskFull, std::memory_order_release);
                                action = Action::Overwrite;
                            }
                        }
                        else if (questions == 2u && overwriteReady && ! unprovedAbort)
                        {
                            retryReady = prompt->status == diskFull && prompt->bucket == State::Task::ConflictBucket::DiskFull &&
                                         std::filesystem::path(prompt->sourcePath) == source / leaves[failed] &&
                                         std::filesystem::path(prompt->destinationPath) == destination / leaves[failed] && prompt->actionCount == 2u &&
                                         PromptHasAction(*prompt, Action::Retry) && PromptHasAction(*prompt, Action::Cancel) && ! prompt->applyToAllEligible &&
                                         ! prompt->applyToAllChecked && ! prompt->skipAllEligible && nextWriteFailure.load(std::memory_order_acquire) == S_OK &&
                                         task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 2u &&
                                         hasExactDestination(original[0], original[1]);
                            if (retryReady && scenario.outcome != RetryOutcome::Cancel)
                            {
                                action = Action::Retry;
                                if (scenario.outcome == RetryOutcome::FullAgain)
                                    nextWriteFailure.store(diskFull, std::memory_order_release);
                                if (changedPair)
                                {
                                    successorPublished = replaceWithSameSizeAndTime((changedSource ? source : destination) / leaves[failed],
                                                                                    changedSource ? incoming[failed] : original[failed]);
                                    if (! successorPublished)
                                        action = Action::Cancel;
                                }
                            }
                        }
                        if (! task.SubmitConflictDecision(generation, action, action == Action::Overwrite))
                            break;
                    }
                    Sleep(2u);
                }
                if (! stop.stop_requested())
                    task.RequestCancel();
            });
            execution = task.ExecuteOperation();
        }
        task.CloseDiscovery();
        const HRESULT finalHr = task.FinalizeTypedItemResults(execution);
        task._resultHr.store(finalHr, std::memory_order_release);

        std::vector<State::TaskDiagnosticEntry> diagnostics;
        fileOperations.CollectDiagnostics(diagnostics);
        const auto haltDiagnostics      = std::ranges::count_if(diagnostics, [&](const auto& entry) noexcept {
            return entry.taskId == task._taskId && entry.category == L"bridge.conflict.collectedDestinationUnavailable";
        });
        const bool exactFullHalt        = haltDiagnostics == 1 && std::ranges::any_of(diagnostics,
                                                                                      [&](const auto& entry) noexcept
        {
            return entry.taskId == task._taskId && entry.category == L"bridge.conflict.collectedDestinationUnavailable" && entry.status == diskFull &&
                   entry.sourcePath == (source / leaves[failed]).native() && entry.destinationPath == (destination / leaves[failed]).native();
        });
        const bool repeated             = scenario.outcome == RetryOutcome::FullAgain;
        const bool recovered            = scenario.outcome == RetryOutcome::Recovered;
        const bool stopped              = scenario.outcome == RetryOutcome::Cancel;
        const HRESULT expectedExecution = repeated || unprovedAbort ? diskFull : changedPair ? changed : stopped ? canceled : S_OK;
        const HRESULT expectedFinal     = unprovedAbort ? incomplete : expectedExecution;
        const uint64_t stageCount       = repeated ? 3u : recovered ? 4u : 2u;
        const auto& builders            = task._sourceItemResultBuilders;
        const auto& item                = builders[folder ? 0u : failed].terminal;
        const auto completedPublished   = [](const auto& builder) noexcept
        {
            const auto& result = builder.terminal;
            return result && result->status == S_OK && result->completion == Completion::Completed && result->publication == Publication::Published &&
                   result->sourceDisposition == FileOperations::SourceDisposition::Retained;
        };
        const auto expectedCompletion = unprovedAbort ? Completion::Indeterminate : stopped ? Completion::Canceled : Completion::Failed;
        const bool haltedAsExpected = item && item->status == expectedFinal && item->completion == expectedCompletion &&
                                      item->publication == (folder ? Publication::Published : Publication::NotPublished) &&
                                      item->sourceDisposition == FileOperations::SourceDisposition::Retained &&
                                      (folder || (builders[1u - failed].terminal && builders[1u - failed].terminal->publication == Publication::NotAttempted));
        const bool typed            = recovered ? std::ranges::all_of(builders, completedPublished) : haltedAsExpected;
        const auto expectedStage    = abortRetained ? FileOperations::OwnedStageDisposition::Retained : FileOperations::OwnedStageDisposition::Unknown;
        const bool stageReceipt     = ! unprovedAbort || (item && item->ownedStageDisposition == expectedStage);
        const auto summary          = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        const auto stages           = task._perf.bridgeStageCreateCount.load(std::memory_order_acquire);
        auto expectedSource         = incoming;
        auto expectedDestination    = original;
        if (recovered)
            expectedDestination = {incoming[0], incoming[1]};
        else if (changedTarget)
            expectedDestination[failed] = successorBytes;
        else if (changedSource)
            expectedSource[failed] = successorBytes;
        const bool disk = holds(source / leaves[0], expectedSource[0]) && holds(source / leaves[1], expectedSource[1]) &&
                          holds(source / leaves[2], expectedSource[2]) && hasExactDestination(expectedDestination[0], expectedDestination[1], unprovedAbort) &&
                          (! changedPair || holds(parked, changedSource ? incoming[failed] : original[failed]));
        const bool diagnostic       = repeated || unprovedAbort ? exactFullHalt : haltDiagnostics == 0;
        const auto abortDiagnostics = std::ranges::count_if(diagnostics,
                                                            [&](const auto& entry) noexcept
        {
            const auto* reportedLeaf = std::get_if<std::wstring>(&entry.userText.argument);
            return entry.userText.messageId == IDS_FMT_FILEOPS_DIAG_STAGE_CLEANUP_UNCONFIRMED && reportedLeaf && ! retainedLeaf.empty() &&
                   *reportedLeaf == retainedLeaf && entry.taskId == task._taskId &&
                   entry.category == (abortUnknown ? L"bridge.stage.abortUnknown" : L"bridge.stage.abortFailed") &&
                   entry.status == (abortUnknown ? incomplete : E_ACCESSDENIED) && entry.sourcePath == (source / leaves[failed]).native() &&
                   entry.destinationPath == (destination / leaves[failed]).native();
        });
        const bool passed = overwriteReady && retryReady == ! unprovedAbort && (! changedPair || successorPublished) &&
                            questions == (unprovedAbort ? 1u : 2u) && stages == stageCount && nextWriteFailure.load(std::memory_order_acquire) == S_OK &&
                            execution == expectedExecution && finalHr == expectedFinal && diagnostic && abortDiagnostics == (unprovedAbort ? 1 : 0) && typed &&
                            stageReceipt && disk && summary.completedWorkItemCount == (recovered ? 3u : 1u) &&
                            summary.failedWorkItemCount == (repeated || changedPair ? 1u : 0u) && summary.skippedWorkItemCount == 0u &&
                            summary.indeterminateWorkItemCount == (unprovedAbort ? 1u : 0u) && summary.retainedOwnedStageCount == (abortRetained ? 1u : 0u) &&
                            summary.unknownOwnedStageCount == (abortUnknown ? 1u : 0u) &&
                            ((! recovered && ! stopped) || (summary.warningCount == 0u && summary.errorCount == 0u));
        AppendLog(std::format(L"Collected replacement destination Retry {}: execution=0x{:08X}, final=0x{:08X}, questions={}, stages={}, "
                              L"overwriteReady={}, retryReady={}, changedOccupant={}, haltDiagnostics={}, abortDiagnostics={}, "
                              L"typed={}, stageReceipt={}, disk={}, completed={}, failed={}, indeterminate={}, warnings={}, errors={}, passed={}.",
                              scenario.name,
                              static_cast<unsigned long>(execution),
                              static_cast<unsigned long>(finalHr),
                              questions,
                              stages,
                              overwriteReady,
                              retryReady,
                              successorPublished,
                              haltDiagnostics,
                              abortDiagnostics,
                              typed,
                              stageReceipt,
                              disk,
                              summary.completedWorkItemCount,
                              summary.failedWorkItemCount,
                              summary.indeterminateWorkItemCount,
                              summary.warningCount,
                              summary.errorCount,
                              passed));
        if (! passed)
            return false;
    }
    return true;
}

[[nodiscard]] bool RunCollectedBridgeLockedCopySelfTest(FolderWindow::FileOperationState& fileOperations,
                                                        const wil::com_ptr<IFileSystem>& localFileSystem,
                                                        const std::filesystem::path& testRoot,
                                                        bool includeDiskFull) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    enum class Scenario : uint8_t
    {
        Released,
        OneStillLocked,
        ChangedSourceAndDestination,
        SourceRelockedAfterProbe,
        DestinationFullAfterPublication,
        WriteProtectedDestination,
        NativeReleased
    };
    const auto root = testRoot / L"collected-source-locks";
    wil::com_ptr<IFileSystemIO> io;
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const FileOperations::QualifiedEndpoint endpoint{
        .pluginId                 = L"builtin/file-system",
        .instanceId               = L"host/default",
        .profileId                = L"local",
        .rootId                   = L"local-test-volume",
        .pathIdentity             = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
        .verificationHostReadback = true,
        .cancellationRouteClass   = FileOperations::CancellationRouteClass::Bounded,
    };
    constexpr std::string_view input = "source payload";
    constexpr std::string_view other = "different data";
    static_assert(input.size() == other.size());
    const auto holds = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };
    const auto missing = [](const std::filesystem::path& path) noexcept
    { return GetFileAttributesW(path.c_str()) == INVALID_FILE_ATTRIBUTES && GetLastError() == ERROR_FILE_NOT_FOUND; };
    for (const Scenario scenario : {Scenario::Released,
                                    Scenario::OneStillLocked,
                                    Scenario::ChangedSourceAndDestination,
                                    Scenario::SourceRelockedAfterProbe,
                                    Scenario::DestinationFullAfterPublication,
                                    Scenario::WriteProtectedDestination,
                                    Scenario::NativeReleased})
    {
        if (! includeDiskFull && scenario == Scenario::DestinationFullAfterPublication)
            continue;
        const auto caseRoot              = root / std::to_wstring(static_cast<unsigned int>(scenario));
        const auto source                = caseRoot / L"source" / L"tree";
        const auto destinationRoot       = caseRoot / L"destination";
        const auto destination           = destinationRoot / source.filename();
        const auto parked                = caseRoot / L"parked-source.txt";
        const bool native                = scenario == Scenario::NativeReleased;
        const bool testDrift             = scenario == Scenario::ChangedSourceAndDestination;
        const bool testRelock            = scenario == Scenario::SourceRelockedAfterProbe;
        const HRESULT destinationFailure = scenario == Scenario::DestinationFullAfterPublication ? HRESULT_FROM_WIN32(ERROR_DISK_FULL)
                                           : scenario == Scenario::WriteProtectedDestination     ? HRESULT_FROM_WIN32(ERROR_WRITE_PROTECT)
                                                                                                 : S_OK;
        const bool testDestinationHalt   = FAILED(destinationFailure);
        const size_t lockedCount         = testDestinationHalt ? 2u : testDrift || testRelock ? 3u : 10u;
        const bool large                 = (native || scenario == Scenario::Released) && GetEnvVarTrimmed(L"REDSALAMANDER_FILEOPS_COLLECTED_10K") == L"1";
        const size_t unlockedCount       = large                                             ? 10'000u - lockedCount
                                           : scenario == Scenario::WriteProtectedDestination ? 0u
                                           : testDestinationHalt || testDrift || testRelock  ? 1u
                                                                                             : 90u;
        // Bound the extended fixture to one pair of trees, even on volumes with large allocation units.
        const auto releaseTrees = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(caseRoot)); });
        if (! RecreateEmptyDirectory(source) || ! RecreateEmptyDirectory(destination))
            return false;
        std::vector<std::filesystem::path> independentLeaves;
        for (size_t index = 0u; index < unlockedCount; ++index)
        {
            const auto& leaf = independentLeaves.emplace_back(std::format(L"zz-independent-{:02}.txt", index));
            if (! WriteFileTextFsIo(io, source / leaf, input))
                return false;
        }
        std::vector<std::filesystem::path> leaves;
        std::vector<wil::unique_hfile> locks(lockedCount);
        for (size_t index = 0u; index < lockedCount; ++index)
        {
            const auto& name = leaves.emplace_back(std::format(L"locked-{:02}.txt", index));
            const auto leaf  = source / name;
            if (! WriteFileTextFsIo(io, leaf, input))
                return false;
            locks[index].reset(
                CreateFileW(leaf.c_str(), GENERIC_READ, FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
            if (! locks[index])
                return false;
        }
        const auto allIndependentPublished = [&]() noexcept
        { return std::ranges::all_of(independentLeaves, [&](const auto& leaf) noexcept { return holds(destination / leaf, input); }); };

        FileOperations::TransferPlan transfer{};
        transfer.intent                         = FileOperations::TransferIntent::Copy;
        transfer.strategy                       = FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.selectedItems                  = {{.providerPath = source.native()}};
        transfer.destination.providerFolderPath = destinationRoot.native();
        transfer.options.verifyAfterCopy        = scenario == Scenario::OneStillLocked || testRelock;
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._operation                = FILESYSTEM_COPY;
        task._executionMode            = State::ExecutionMode::PerItem;
        task._flags                    = scenario == Scenario::WriteProtectedDestination
                                             ? static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR)
                                             : FILESYSTEM_FLAG_RECURSIVE;
        task._fileSystem               = localFileSystem;
        task._sourcePaths              = {source};
        task._sourcePluginId           = endpoint.pluginId;
        task._sourcePluginShortId      = L"file";
        task._sourceInstanceContext    = endpoint.instanceId;
        task._sourcePathAttributesHint = {FILE_ATTRIBUTE_DIRECTORY};
        task._perItemMaxConcurrency    = 4u;
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = native ? wil::com_ptr<IFileSystem>{} : localFileSystem,
                                        .folder          = destinationRoot,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto removeDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;
        if (native)
            task.BeginDiscovery();

        bool intervention      = true;
        unsigned int questions = 0u;
        HRESULT execution      = E_PENDING;
        std::filesystem::path failedRetry;
        auto& nextWriteFailure       = FolderWindowFileOperationsStateInternal::g_fileOpsBridgeNextWriteFailure;
        const auto resetWriteFailure = wil::scope_exit([&]() noexcept
        {
            if (testDestinationHalt)
                nextWriteFailure.store(S_OK, std::memory_order_release);
        });
        auto& relockGate             = FolderWindowFileOperationsStateInternal::g_fileOpsCollectedCopyLockedRetryPausePoint;
        const auto releaseGate       = wil::scope_exit([&]() noexcept
        {
            if (testRelock)
                relockGate.Release();
        });
        {
            const std::jthread answer([&](std::stop_token stop) noexcept
            {
                uint64_t generation      = 0u;
                const ULONGLONG deadline = GetTickCount64() + SelfTest::ScaleTimeout(large ? 600'000u : 30'000u);
                std::filesystem::path relockedLeaf;
                wil::unique_hfile relock;
                while (! stop.stop_requested() && GetTickCount64() < deadline)
                {
                    if (testRelock && ! relock && relockGate.HasEntered())
                    {
                        relock.reset(CreateFileW((source / relockedLeaf).c_str(),
                                                 GENERIC_READ,
                                                 FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                 nullptr,
                                                 OPEN_EXISTING,
                                                 FILE_ATTRIBUTE_NORMAL,
                                                 nullptr));
                        intervention = intervention && static_cast<bool>(relock);
                        relockGate.Release();
                    }
                    const auto prompt = TryGetConflictPromptCopy(&task);
                    if (prompt && prompt->buttonsPublishable && ! prompt->metadataLoading && prompt->generation != generation)
                    {
                        Action answer = Action::Cancel;
                        if (prompt->bucket != State::Task::ConflictBucket::SharingViolation)
                            intervention = false;
                        else if (questions == 0u)
                        {
                            intervention = prompt->remainingQuestions == lockedCount && PromptHasAction(*prompt, Action::RetryAllLocked) &&
                                           allIndependentPublished() &&
                                           task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == (native ? 0u : unlockedCount) &&
                                           std::ranges::all_of(leaves, [&](const auto& leaf) noexcept { return missing(destination / leaf); });
                            if (native)
                                intervention = intervention && task._debugNativeDeferredCopyCount.load(std::memory_order_acquire) == lockedCount &&
                                               task._bridgeSourceDirectoryEnumerationCount.load(std::memory_order_acquire) == 0u;
                            const size_t releaseCount = scenario == Scenario::OneStillLocked ? lockedCount - 1u : lockedCount;
                            for (size_t index = 0u; index < releaseCount; ++index)
                                locks[index].reset();
                            if (testDrift && intervention)
                            {
                                intervention = MoveFileExW((source / leaves[0]).c_str(), parked.c_str(), 0u) != FALSE &&
                                               WriteFileTextFsIo(io, source / leaves[0], other) && WriteFileTextFsIo(io, destination / leaves[1], other);
                            }
                            if (testRelock && intervention)
                            {
                                relockedLeaf = std::filesystem::path(prompt->sourcePath).filename();
                                intervention = std::ranges::find(leaves, relockedLeaf) != leaves.end();
                                if (intervention)
                                    relockGate.Set(true);
                            }
                            if (testDestinationHalt && intervention)
                            {
                                failedRetry  = std::filesystem::path(prompt->sourcePath).filename();
                                intervention = std::ranges::find(leaves, failedRetry) != leaves.end();
                                if (intervention)
                                    nextWriteFailure.store(destinationFailure, std::memory_order_release);
                            }
                            if (intervention)
                                answer = Action::RetryAllLocked;
                        }
                        else if (questions == 1u && (scenario == Scenario::OneStillLocked || testRelock))
                        {
                            const auto& remainingLeaf = testRelock ? relockedLeaf : leaves.back();
                            intervention              = intervention && prompt->remainingQuestions == 1u && prompt->attemptCount == 1u &&
                                                        std::filesystem::path(prompt->sourcePath) == source / remainingLeaf &&
                                                        ! PromptHasAction(*prompt, Action::RetryAllLocked) && PromptHasAction(*prompt, Action::Retry) &&
                                                        missing(destination / remainingLeaf) && std::ranges::all_of(leaves, [&](const auto& leaf) noexcept {
                                return leaf == remainingLeaf || holds(destination / leaf, input);
                            }) && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == unlockedCount + lockedCount - 1u;
                            if (testRelock)
                            {
                                intervention = intervention && relock && ! relockGate.HasTimedOut();
                                relock.reset();
                            }
                            if (intervention)
                                answer = testRelock ? Action::Retry : Action::Skip;
                        }
                        else
                            intervention = false;

                        if (! task.SubmitConflictDecision(prompt->generation, answer, false))
                            break;
                        ++questions;
                        generation = prompt->generation;
                    }
                    Sleep(2u);
                }
                if (! stop.stop_requested())
                    task.RequestCancel();
            });
            execution = task.ExecuteOperation();
        }
        for (auto& lock : locks)
            lock.reset();
        if (native)
            task.CloseDiscovery();
        const HRESULT finalHr = task.FinalizeTypedItemResults(execution);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        bool passed        = intervention && allIndependentPublished();
        if (scenario == Scenario::Released || native || testRelock)
            passed = passed && questions == (testRelock ? 2u : 1u) && finalHr == S_OK && summary.completedWorkItemCount == unlockedCount + lockedCount &&
                     summary.failedWorkItemCount == 0u && summary.skippedWorkItemCount == 0u;
        else if (scenario == Scenario::OneStillLocked)
            passed = passed && questions == 2u && summary.completedWorkItemCount == unlockedCount + lockedCount - 1u && summary.failedWorkItemCount == 0u &&
                     summary.skippedWorkItemCount == 1u;
        else if (testDestinationHalt)
        {
            std::vector<State::TaskDiagnosticEntry> diagnostics;
            fileOperations.CollectDiagnostics(diagnostics);
            const bool exactFailure = std::ranges::any_of(diagnostics,
                                                          [&](const auto& entry) noexcept
            {
                return entry.taskId == task._taskId && entry.category == L"bridge.conflict.collectedDestinationUnavailable" &&
                       entry.status == destinationFailure && entry.sourcePath == (source / failedRetry).native() &&
                       entry.destinationPath == (destination / failedRetry).native();
            });
            std::error_code error;
            size_t destinationEntries = 0u;
            for (std::filesystem::directory_iterator entry(destination, error), end; ! error && entry != end; entry.increment(error))
                ++destinationEntries;
            const auto& item = task._sourceItemResultBuilders.front().terminal;
            passed =
                passed && questions == 1u && execution == destinationFailure && finalHr == destinationFailure && exactFailure &&
                nextWriteFailure.load(std::memory_order_acquire) == S_OK && item && item->status == destinationFailure &&
                item->publication == (unlockedCount == 0u ? FileOperations::PublicationState::NotPublished : FileOperations::PublicationState::Published) &&
                item->sourceDisposition == FileOperations::SourceDisposition::Retained && item->completion == FileOperations::ItemCompletion::Failed &&
                summary.completedWorkItemCount == unlockedCount && summary.failedWorkItemCount == 1u && summary.skippedWorkItemCount == 0u &&
                summary.indeterminateWorkItemCount == 0u && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == unlockedCount + 1u &&
                ! error && destinationEntries == unlockedCount;
        }
        else
            passed = passed && questions == 1u && finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && summary.completedWorkItemCount == 2u &&
                     summary.failedWorkItemCount == 2u && summary.skippedWorkItemCount == 0u && holds(parked, input);
        for (size_t index = 0u; index < leaves.size(); ++index)
        {
            const bool sourceChanged = testDrift && index == 0u;
            const bool targetChanged = testDrift && index == 1u;
            const bool skipped       = scenario == Scenario::OneStillLocked && index == lockedCount - 1u;
            passed                   = passed && holds(source / leaves[index], sourceChanged ? other : input) &&
                                       (sourceChanged || skipped || testDestinationHalt ? missing(destination / leaves[index])
                                                                                        : holds(destination / leaves[index], targetChanged ? other : input));
        }
        if (native)
        {
            const auto leafCount = unlockedCount + lockedCount;
            std::error_code error;
            size_t destinationEntries = 0u;
            for (std::filesystem::directory_iterator entry(destination, error), end; ! error && entry != end; entry.increment(error))
                ++destinationEntries;
            const auto& rootResult = task._sourceItemResultBuilders.front().terminal;
            passed                 = passed && ! error && destinationEntries == leafCount &&
                                     std::ranges::all_of(independentLeaves, [&](const auto& leaf) noexcept { return holds(source / leaf, input); }) &&
                                     task._perf.bridgeStageCreateCount.load() == lockedCount && task._perf.bridgePublicationCount.load() == lockedCount &&
                                     task._bridgeSourceDirectoryEnumerationCount.load() == 0u && task._discoveryGrowthAfterCloseCount.load() == 0u &&
                                     task._discoveredFileCount.load() == leafCount && task._discoveredDirectoryCount.load() == 1u &&
                                     task._discoveredTotalBytes.load() == leafCount * input.size() && task._fileWorkPublishedFiles == leafCount && rootResult &&
                                     rootResult->publication == FileOperations::PublicationState::Published &&
                                     rootResult->sourceDisposition == FileOperations::SourceDisposition::Retained &&
                                     rootResult->completion == FileOperations::ItemCompletion::Completed && summary.indeterminateWorkItemCount == 0u &&
                                     summary.warningCount == 0u && summary.errorCount == 0u;
            if (! passed)
                AppendLog(std::format(L"Native lock replay: deferred={}, bridge publications={}, bridge listings={}, discovered files={}, directories={}, "
                                      L"bytes={}, late discovery={}, published files={}, destination entries={}",
                                      task._debugNativeDeferredCopyCount.load(),
                                      task._perf.bridgePublicationCount.load(),
                                      task._bridgeSourceDirectoryEnumerationCount.load(),
                                      task._discoveredFileCount.load(),
                                      task._discoveredDirectoryCount.load(),
                                      task._discoveredTotalBytes.load(),
                                      task._discoveryGrowthAfterCloseCount.load(),
                                      task._fileWorkPublishedFiles,
                                      destinationEntries));
        }
        AppendLog(std::format(
            L"Collected source locks case {}: execute=0x{:08X}, status=0x{:08X}, questions={}, stages={}, copied={}, skipped={}, failed={}, passed={}.",
            static_cast<unsigned int>(scenario),
            static_cast<unsigned long>(execution),
            static_cast<unsigned long>(finalHr),
            questions,
            task._perf.bridgeStageCreateCount.load(std::memory_order_acquire),
            summary.completedWorkItemCount,
            summary.skippedWorkItemCount,
            summary.failedWorkItemCount,
            passed));
        if (! passed)
            return false;
    }
    return true;
}

[[nodiscard]] bool RunNestedCollectedBridgeCopySelfTest(FolderWindow::FileOperationState& fileOperations,
                                                        const wil::com_ptr<IFileSystem>& localFileSystem,
                                                        const std::filesystem::path& testRoot) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    enum class Scenario : uint8_t
    {
        Serial,
        Parallel,
        PlainParentSwap,
        JunctionParentSwap,
        PlainRootSwap,
        JunctionRootSwap
    };
    const auto root = testRoot / L"nested-collected-copy";
    wil::com_ptr<IFileSystemIO> io;
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup      = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const auto providerInfo = localFileSystem.try_query<IInformations>();
    std::string originalConfiguration;
    if (! providerInfo || ! BackupPluginConfiguration(providerInfo.get(), originalConfiguration))
    {
        AppendLog(L"Nested collected Copy: could not read the Local provider configuration.");
        return false;
    }
    const uint32_t originalLimit = FileOperations::GetSharedParallelTransferLimit();
    bool configurationRestored   = false;
    const auto restore           = wil::scope_exit([&]() noexcept
    {
        SetSelfTestSharedTransferLimit(originalLimit);
        if (! configurationRestored && ! SetPluginConfiguration(providerInfo.get(), originalConfiguration))
            AppendLog(L"Nested collected Copy: failed to restore the Local provider configuration.");
    });
    if (! SetPluginConfiguration(providerInfo.get(), R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":2})json"))
    {
        AppendLog(L"Nested collected Copy: could not set the Local worker budget.");
        return false;
    }
    SetSelfTestSharedTransferLimit(2u);
    const FileOperations::QualifiedEndpoint endpoint{
        .pluginId                 = L"builtin/file-system",
        .instanceId               = L"host/default",
        .profileId                = L"local",
        .rootId                   = L"local-test-volume",
        .pathIdentity             = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
        .verificationHostReadback = true,
        .cancellationRouteClass   = FileOperations::CancellationRouteClass::Bounded,
    };
    constexpr std::string_view incoming = "new nested file";
    constexpr std::string_view original = "existing nested file";
    const auto holds                    = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };
    for (const Scenario scenario :
         {Scenario::Serial, Scenario::Parallel, Scenario::PlainParentSwap, Scenario::JunctionParentSwap, Scenario::PlainRootSwap, Scenario::JunctionRootSwap})
    {
        const bool atRoot          = scenario == Scenario::PlainRootSwap || scenario == Scenario::JunctionRootSwap;
        const bool plainSwap       = scenario == Scenario::PlainParentSwap || scenario == Scenario::PlainRootSwap;
        const bool junctionSwap    = scenario == Scenario::JunctionParentSwap || scenario == Scenario::JunctionRootSwap;
        const bool changedParent   = plainSwap || junctionSwap;
        const auto caseRoot        = root / std::to_wstring(static_cast<unsigned int>(scenario));
        const auto source          = caseRoot / L"source" / L"tree";
        const auto destinationRoot = caseRoot / L"destination";
        const auto destination     = destinationRoot / source.filename();
        const auto relativeFile    = atRoot ? std::filesystem::path(L"conflict.txt") : std::filesystem::path(L"00-branch") / L"nested" / L"conflict.txt";
        const auto sourceFile      = source / relativeFile;
        const auto occupant        = destination / relativeFile;
        const std::array additionalLeaves{relativeFile.parent_path() / L"same-folder.txt",
                                          std::filesystem::path(L"01-branch") / L"nested" / L"other-folder.txt"};
        const auto parent      = occupant.parent_path();
        const auto parked      = caseRoot / L"parked";
        const auto replacement = caseRoot / L"replacement";
        const auto safeLeaf    = L"zz-independent.txt";
        if (! RecreateEmptyDirectory(sourceFile.parent_path()) || ! RecreateEmptyDirectory(parent) || ! WriteFileTextFsIo(io, sourceFile, incoming) ||
            ! WriteFileTextFsIo(io, occupant, original) || ! WriteFileTextFsIo(io, source / safeLeaf, incoming))
            return false;
        std::error_code hardLinkError;
        if (plainSwap &&
            (! RecreateEmptyDirectory(replacement) || ! Common::Testing::CreateSandboxedHardLink(replacement / occupant.filename(), occupant, hardLinkError)))
            return false;
        if (! changedParent)
        {
            std::error_code ec;
            for (const auto& leaf : additionalLeaves)
            {
                std::filesystem::create_directories((source / leaf).parent_path(), ec);
                if (ec)
                    return false;
                std::filesystem::create_directories((destination / leaf).parent_path(), ec);
                if (ec || ! WriteFileTextFsIo(io, source / leaf, incoming) || ! WriteFileTextFsIo(io, destination / leaf, original))
                    return false;
            }
        }

        FileOperations::TransferPlan transfer{};
        transfer.intent                         = FileOperations::TransferIntent::Copy;
        transfer.strategy                       = FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.selectedItems                  = {{.providerPath = source.native()}};
        transfer.destination.providerFolderPath = destinationRoot.native();
        transfer.options.verifyAfterCopy        = scenario == Scenario::Serial;
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._operation                = FILESYSTEM_COPY;
        task._executionMode            = State::ExecutionMode::PerItem;
        task._flags                    = FILESYSTEM_FLAG_RECURSIVE;
        task._fileSystem               = localFileSystem;
        task._sourcePaths              = {source};
        task._sourcePluginId           = endpoint.pluginId;
        task._sourcePluginShortId      = L"file";
        task._sourceInstanceContext    = endpoint.instanceId;
        task._sourcePathAttributesHint = {FILE_ATTRIBUTE_DIRECTORY};
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationRoot,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto removeDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;

        // A direct executor fixture owns the production runner's discovery and file-work setup.
        task.BeginDiscovery();
        uint64_t answeredGeneration = 0u;
        bool sawDeferredLeaf        = false;
        bool foldersKnownAtPrompt   = false;
        uint64_t foldersAtPrompt    = 0u;
        bool interventionSucceeded  = true;
        HRESULT execution           = E_PENDING;
        {
            const std::jthread answer([&](std::stop_token stop) noexcept
            {
                const ULONGLONG deadline = GetTickCount64() + SelfTest::ScaleTimeout(30'000u);
                while (! stop.stop_requested() && GetTickCount64() < deadline)
                {
                    const auto prompt = TryGetConflictPromptCopy(&task);
                    if (prompt && prompt->buttonsPublishable && ! prompt->metadataLoading && prompt->generation != answeredGeneration)
                    {
                        if (answeredGeneration != 0u)
                        {
                            interventionSucceeded = false;
                            break;
                        }
                        const std::filesystem::path askedSource(prompt->sourcePath);
                        const std::filesystem::path askedDestination(prompt->destinationPath);
                        const bool found     = (askedSource == sourceFile && askedDestination == occupant) ||
                                               (! changedParent && std::ranges::any_of(additionalLeaves, [&](const auto& leaf) noexcept {
                            return askedSource == source / leaf && askedDestination == destination / leaf;
                        }));
                        foldersKnownAtPrompt = task._copiedFolderCountKnown.load(std::memory_order_acquire);
                        foldersAtPrompt      = task._copiedFolderCount.load(std::memory_order_acquire);
                        sawDeferredLeaf = prompt->remainingQuestions == (changedParent ? 1u : 3u) && found && foldersKnownAtPrompt && foldersAtPrompt == 0u &&
                                          holds(destination / safeLeaf, incoming) && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u;
                        Action wanted   = Action::Overwrite;
                        if (plainSwap)
                        {
                            wanted = Action::KeepBoth;
                            // The old file remains at the requested leaf via a pre-created hard link.
                            interventionSucceeded =
                                MoveFileExW(parent.c_str(), parked.c_str(), 0u) != FALSE && MoveFileExW(replacement.c_str(), parent.c_str(), 0u) != FALSE;
                        }
                        else if (junctionSwap)
                        {
                            // The request now goes through a junction to the same exact file.
                            interventionSucceeded = MoveFileExW(parent.c_str(), parked.c_str(), 0u) != FALSE && TryCreateJunction(parent, parked);
                        }
                        if (interventionSucceeded && PromptHasAction(*prompt, wanted) &&
                            task.SubmitConflictDecision(prompt->generation, wanted, ! changedParent))
                        {
                            answeredGeneration = prompt->generation;
                            continue;
                        }
                        break;
                    }
                    Sleep(2u);
                }
                if (! stop.stop_requested())
                    task.RequestCancel();
            });
            execution = task.ExecuteOperation();
        }
        task.CloseDiscovery();
        const HRESULT finalHr = task.FinalizeTypedItemResults(execution);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary          = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        const bool walkedInParallel = task._bridgeDirectoryEnsureCount.load(std::memory_order_acquire) != 0u;
        const bool answered         = answeredGeneration != 0u;
        const uint64_t folders      = task._copiedFolderCount.load(std::memory_order_acquire);
        const bool foldersKnown     = task._copiedFolderCountKnown.load(std::memory_order_acquire);
        const bool originalIntact   = holds(sourceFile, incoming);
        const bool occupantCorrect  = holds(occupant, changedParent ? original : incoming);
        const bool independentCopy  = holds((atRoot && changedParent ? parked : destination) / safeLeaf, incoming);
        const bool retained         = finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && summary.failedWorkItemCount == 1u &&
                                      holds(parked / occupant.filename(), original) && ! std::filesystem::exists(parent / L"conflict (2).txt") &&
                                      ! std::filesystem::exists(parked / L"conflict (2).txt");
        bool passed = answered && sawDeferredLeaf && interventionSucceeded && originalIntact && occupantCorrect && independentCopy && foldersKnown &&
                      summary.skippedWorkItemCount == 0u && summary.completedWorkItemCount == (changedParent ? 1u : 4u) &&
                      (scenario == Scenario::Serial ? ! walkedInParallel : walkedInParallel) &&
                      (changedParent ? retained && folders == 0u : finalHr == S_OK && summary.failedWorkItemCount == 0u && folders == 5u);
        if (! changedParent)
        {
            for (const auto& leaf : additionalLeaves)
                passed = passed && holds(source / leaf, incoming) && holds(destination / leaf, incoming);
        }
        AppendLog(std::format(L"Nested collected Copy case {}: status=0x{:08X}, answered={}, deferred={}, intervention={}, parallel={}, budget={}, copied={}, "
                              L"skipped={}, failed={}, "
                              L"folders at prompt={}/{}, final folders={}/{}, original={}, occupant={}, independent={}, passed={}.",
                              static_cast<unsigned int>(scenario),
                              static_cast<unsigned long>(finalHr),
                              answered,
                              sawDeferredLeaf,
                              interventionSucceeded,
                              walkedInParallel,
                              task._perItemMaxConcurrencyBudget,
                              summary.completedWorkItemCount,
                              summary.skippedWorkItemCount,
                              summary.failedWorkItemCount,
                              foldersAtPrompt,
                              foldersKnownAtPrompt,
                              folders,
                              foldersKnown,
                              originalIntact,
                              occupantCorrect,
                              independentCopy,
                              passed));
        if (! passed)
            return false;
    }
    configurationRestored = SetPluginConfiguration(providerInfo.get(), originalConfiguration);
    return configurationRestored;
}

// The collector may defer a file only while unrelated work can proceed and the queued observations can be proved again.
[[nodiscard]] bool RunCollectedBridgeCopySelfTest(FolderWindow::FileOperationState& fileOperations,
                                                  const wil::com_ptr<IFileSystem>& localFileSystem,
                                                  const std::filesystem::path& testRoot,
                                                  bool includeDiskFull) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    enum class Scenario : uint8_t
    {
        Replace,
        Cancel,
        ChangedDestination,
        ChangedSource,
        KeepBothWithoutDeleteSharing,
        SkipWithoutDeleteSharing,
        SkipAfterBothInputsChanged,
        OverwriteDestinationEditedWhileWaiting,
        ContinueAfterChangedSource,
        ContinueAfterLateDestinationLock,
        SourceReplacedDuringTransfer,
        OverwriteBlocksLateWriter,
        RecordLimit,
        PathLimit,
        ReleaseOverwriteAuthorityOnSourceLock,
        PresetSkipAtScale,
        CapSkipBeforeUnmatchedQuestion,
        DestinationChangedBeforeQuestion,
        CancelAfterDeferredPublication,
    };
    const auto root = testRoot / L"collected-bridge-copy";
    wil::com_ptr<IFileSystemIO> io;
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const FileOperations::QualifiedEndpoint endpoint{
        .pluginId                 = L"builtin/file-system",
        .instanceId               = L"host/default",
        .profileId                = L"local",
        .rootId                   = L"local-test-volume",
        .pathIdentity             = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
        .verificationHostReadback = true,
        .cancellationRouteClass   = FileOperations::CancellationRouteClass::Bounded,
    };
    // Direct executions can reuse both the display ID and the default admission key.
    // The earlier name is never part of the second operation, even while its owner is alive.
    {
        const auto publish = [&](State::Task& publisher, const std::filesystem::path& path) noexcept
        {
            State::MutationInterlockScopes scopes;
            auto& scope        = scopes.emplace_back();
            scope.access       = FileOperations::MutationInterlockAccess::PublishDestination;
            scope.endpoint     = endpoint;
            scope.providerPath = path.native();
            publisher.InstallPreparedMutationInterlockScopes(std::move(scopes), false);
            publisher.NoteLiveOutputPublished(path.native());
        };
        const auto oldPath     = root / L"previous.txt";
        const auto currentPath = root / L"current.txt";
        auto previous          = std::make_unique<State::Task>(fileOperations);
        auto current           = std::make_unique<State::Task>(fileOperations);
        publish(*previous, oldPath);
        publish(*current, currentPath);
        const auto isolated = [&]() noexcept
        {
            return fileOperations.MatchPublishedDestination(*current, currentPath.native()) == FileOperations::PriorTaskOutput::SameName &&
                   fileOperations.MatchPublishedDestination(*current, oldPath.native()) == FileOperations::PriorTaskOutput::None;
        };
        const std::weak_ptr<const State::MutationInterlockScopes> oldOwner = previous->LoadMutationInterlockScopes();
        const bool distinct                                                = isolated();
        previous.reset();
        if (! distinct || ! oldOwner.expired() || ! isolated())
        {
            AppendLog(L"Collected Copy reused a prior operation's publication index or retained its scopes.");
            return false;
        }
    }
    constexpr std::string_view incomingBytes          = "incoming file";
    constexpr std::string_view existingBytes          = "original destination";
    constexpr std::string_view changedBytes           = "external edit while the first question was open";
    constexpr std::string_view replacementSourceBytes = "new source!!!";
    static_assert(replacementSourceBytes.size() == incomingBytes.size());
    const auto holds = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };

    bool allPassed = true;
    for (const Scenario scenario : {Scenario::Replace,
                                    Scenario::Cancel,
                                    Scenario::ChangedDestination,
                                    Scenario::ChangedSource,
                                    Scenario::KeepBothWithoutDeleteSharing,
                                    Scenario::SkipWithoutDeleteSharing,
                                    Scenario::SkipAfterBothInputsChanged,
                                    Scenario::OverwriteDestinationEditedWhileWaiting,
                                    Scenario::ContinueAfterChangedSource,
                                    Scenario::ContinueAfterLateDestinationLock,
                                    Scenario::SourceReplacedDuringTransfer,
                                    Scenario::OverwriteBlocksLateWriter,
                                    Scenario::RecordLimit,
                                    Scenario::PathLimit,
                                    Scenario::ReleaseOverwriteAuthorityOnSourceLock,
                                    Scenario::PresetSkipAtScale,
                                    Scenario::CapSkipBeforeUnmatchedQuestion,
                                    Scenario::DestinationChangedBeforeQuestion,
                                    Scenario::CancelAfterDeferredPublication})
    {
        const bool testPreset   = scenario == Scenario::PresetSkipAtScale;
        const bool testCapDrain = scenario == Scenario::CapSkipBeforeUnmatchedQuestion;
        auto caseRoot           = root / std::to_wstring(static_cast<unsigned int>(testPreset ? Scenario::RecordLimit : scenario));
        if (scenario == Scenario::PathLimit)
        {
            for (unsigned int depth = 0u; depth < 12u; ++depth)
                caseRoot /= std::wstring(220u, L'a');
        }
        const auto source               = caseRoot / L"source" / L"tree";
        const auto destinationRoot      = caseRoot / L"destination";
        const auto destination          = destinationRoot / source.filename();
        const bool expectsLimit         = scenario == Scenario::RecordLimit || scenario == Scenario::PathLimit || testCapDrain;
        const bool blockReplacement     = scenario == Scenario::KeepBothWithoutDeleteSharing || scenario == Scenario::SkipWithoutDeleteSharing;
        const bool continueAfterChange  = scenario == Scenario::ContinueAfterChangedSource;
        const bool testLateLock         = scenario == Scenario::ContinueAfterLateDestinationLock;
        const bool testSourceSwap       = scenario == Scenario::SourceReplacedDuringTransfer;
        const bool testLateWriter       = scenario == Scenario::OverwriteBlocksLateWriter;
        const bool testAuthorityRelease = scenario == Scenario::ReleaseOverwriteAuthorityOnSourceLock;
        const bool testObservedMetadata = scenario == Scenario::DestinationChangedBeforeQuestion;
        const bool testPublishedCancel  = scenario == Scenario::CancelAfterDeferredPublication;
        constexpr size_t recordLimit    = 512u;
        const size_t collisionCount     = scenario == Scenario::RecordLimit || testPreset ? 2'000u
                                          : scenario == Scenario::PathLimit               ? 425u
                                          : testCapDrain                                  ? recordLimit + 1u
                                          : continueAfterChange || testLateLock           ? 3u
                                          : testAuthorityRelease                          ? 1u
                                                                                          : 2u;
        // The asking pass left all 2,000 pairs intact. Reuse them for the separate preset pass.
        if (! testPreset &&
            (! RecreateEmptyDirectory(source) || ! RecreateEmptyDirectory(destination) || ! WriteFileTextFsIo(io, source / L"safe.txt", incomingBytes)))
            return false;
        std::vector<std::filesystem::path> collisions;
        std::vector<wil::unique_hfile> destinationReadHandles;
        size_t retainedPathBytes  = 0u;
        const size_t fixtureCount = collisionCount + static_cast<size_t>(testCapDrain);
        for (size_t index = 0u; index < fixtureCount; ++index)
        {
            const auto leaf            = std::filesystem::path(std::format(L"collision-{:04}.txt", index));
            const auto sourceFile      = source / leaf;
            const auto destinationFile = destination / leaf;
            if (! testPreset && (! WriteFileTextFsIo(io, sourceFile, incomingBytes) || ! WriteFileTextFsIo(io, destinationFile, existingBytes)))
                return false;
            collisions.push_back(leaf);
            retainedPathBytes += (sourceFile.native().size() + destinationFile.native().size()) * sizeof(wchar_t);
            if (blockReplacement)
            {
                wil::unique_hfile handle(::CreateFileW(destinationFile.c_str(),
                                                       FILE_READ_DATA | FILE_READ_ATTRIBUTES,
                                                       FILE_SHARE_READ | FILE_SHARE_WRITE,
                                                       nullptr,
                                                       OPEN_EXISTING,
                                                       FILE_ATTRIBUTE_NORMAL,
                                                       nullptr));
                if (! handle)
                    return false;
                destinationReadHandles.push_back(std::move(handle));
            }
        }
        // The text alone exceeds the byte limit before the collection can reach its separate record limit.
        if (scenario == Scenario::PathLimit && (collisionCount >= recordLimit || retainedPathBytes <= 4u * 1024u * 1024u))
            return false;

        std::filesystem::path unmatchedLeaf;
        if (testCapDrain)
        {
            // Select the last collision in the provider's listing. The walker consumes that order.
            wil::com_ptr<IFilesInformation> listing;
            unsigned long count = 0u;
            if (FAILED(localFileSystem->ReadDirectoryInfo(source.c_str(), listing.put())) || ! listing || FAILED(listing->GetCount(&count)))
                return false;
            for (unsigned long index = count; index != 0u; --index)
            {
                FileInfo* entry = nullptr;
                if (FAILED(listing->Get(index - 1u, &entry)) || ! entry || entry->FileNameSize % sizeof(wchar_t) != 0u)
                    return false;
                const std::filesystem::path leaf(std::wstring_view(entry->FileName, entry->FileNameSize / sizeof(wchar_t)));
                const auto collision = std::ranges::find(collisions, leaf);
                if (collision != collisions.end())
                {
                    unmatchedLeaf = leaf;
                    collisions.erase(collision);
                    break;
                }
            }
            if (unmatchedLeaf.empty() || ! SelfTest::RemoveAll(destination / unmatchedLeaf))
                return false;
        }
        wil::unique_hfile sourceLock;
        if (testAuthorityRelease || testCapDrain)
        {
            sourceLock.reset(CreateFileW((source / (testCapDrain ? unmatchedLeaf : collisions.front())).c_str(),
                                         GENERIC_READ,
                                         FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                         nullptr,
                                         OPEN_EXISTING,
                                         FILE_ATTRIBUTE_NORMAL,
                                         nullptr));
            if (! sourceLock)
                return false;
        }

        FileOperations::TransferPlan transfer{};
        transfer.intent                         = FileOperations::TransferIntent::Copy;
        transfer.strategy                       = FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.selectedItems                  = {{.providerPath = source.native()}};
        transfer.destination.providerFolderPath = destinationRoot.native();
        transfer.options.verifyAfterCopy        = scenario == Scenario::Replace || testAuthorityRelease || testCapDrain;
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._operation     = FILESYSTEM_COPY;
        task._executionMode = State::ExecutionMode::PerItem;
        task._flags         = continueAfterChange || testLateLock ? static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR)
                                                                  : FILESYSTEM_FLAG_RECURSIVE;
        if (testAuthorityRelease)
            task._flags = static_cast<FileSystemFlags>(task._flags | FILESYSTEM_FLAG_ALLOW_OVERWRITE);
        task._fileSystem               = localFileSystem;
        task._sourcePaths              = {source};
        task._sourcePluginId           = endpoint.pluginId;
        task._sourcePluginShortId      = L"file";
        task._sourceInstanceContext    = endpoint.instanceId;
        task._sourcePathAttributesHint = {FILE_ATTRIBUTE_DIRECTORY};
        task._perItemMaxConcurrency    = 4u;
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationRoot,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        if (testPreset)
            task.SeedPresetCollisionPolicy(FileOperations::PresetCollisionPolicy::Skip);
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;

        // Direct execution bypasses the worker's per-source lifecycle setup.
        task.BeginDiscovery();
        if (testObservedMetadata)
            SetFileOpsConflictMetadataPauseForSelfTest(true, SelfTest::ScaleTimeout(15'000u));
        const auto retireMetadataPause = wil::scope_exit([&]() noexcept
        {
            if (testObservedMetadata)
                SetFileOpsConflictMetadataPauseForSelfTest(false);
        });
        unsigned int questions         = 0u;
        const auto countLimitNotices   = [&]() noexcept
        {
            std::vector<State::TaskDiagnosticEntry> diagnostics;
            fileOperations.CollectDiagnostics(diagnostics);
            return std::ranges::count_if(
                diagnostics, [&](const auto& entry) noexcept { return entry.taskId == task._taskId && entry.category == L"bridge.conflict.collectionLimit"; });
        };
        std::ptrdiff_t firstLimitNotices  = 0;
        unsigned int visibleNotices       = 0u;
        bool firstPromptSafe              = false;
        bool changedDestinationAskedAgain = false;
        bool interventionSucceeded        = true;
        bool lateWriterBlocked            = false;
        bool changedWhileLoading          = false;
        bool canceledAfterPublish         = false;
        auto& publishedGate               = FolderWindowFileOperationsStateInternal::g_fileOpsLiveOutputPublishedPausePoint;
        const auto releasePublishedGate   = wil::scope_exit([&]() noexcept
        {
            if (testPublishedCancel)
                publishedGate.Release();
        });
        std::filesystem::path changedLeaf;
        wil::unique_hfile lateDestinationLock;
        HRESULT execution = E_PENDING;
        auto& ioGate      = FolderWindowFileOperationsStateInternal::g_fileOpsProgressIoGateForSelfTest;
        {
            const std::jthread answer([&](std::stop_token stop) noexcept
            {
                bool lateWriterArmed        = false;
                const auto releaseGate      = wil::scope_exit([&]() noexcept
                {
                    if (lateWriterArmed)
                        ioGate.Release();
                });
                uint64_t answeredGeneration = 0u;
                const ULONGLONG deadline    = GetTickCount64() + SelfTest::ScaleTimeout(60'000u);
                while (! stop.stop_requested())
                {
                    if (GetTickCount64() >= deadline)
                    {
                        interventionSucceeded = false;
                        task.RequestCancel();
                        break;
                    }
                    if (testPublishedCancel && ! canceledAfterPublish && publishedGate.HasEntered())
                    {
                        canceledAfterPublish = true;
                        task.RequestCancel();
                        publishedGate.Release();
                    }
                    if (lateWriterArmed && ioGate.HasEntered(task._taskId))
                    {
                        if (testSourceSwap)
                        {
                            const auto liveSource = source / changedLeaf;
                            const auto parked     = caseRoot / L"parked-source.txt";
                            interventionSucceeded =
                                MoveFileExW(liveSource.c_str(), parked.c_str(), 0u) != FALSE && WriteFileTextFsIo(io, liveSource, replacementSourceBytes);
                        }
                        else
                        {
                            const auto liveDestination = destination / changedLeaf;
                            wil::unique_hfile competingWriter(CreateFileW(liveDestination.c_str(),
                                                                          GENERIC_WRITE,
                                                                          FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                                          nullptr,
                                                                          OPEN_EXISTING,
                                                                          FILE_ATTRIBUTE_NORMAL,
                                                                          nullptr));
                            lateWriterBlocked = ! competingWriter && GetLastError() == ERROR_SHARING_VIOLATION;
                        }
                        ioGate.Release();
                        lateWriterArmed = false;
                    }
                    if (testObservedMetadata && ! changedWhileLoading && HasFileOpsConflictMetadataPauseEnteredForSelfTest())
                    {
                        // The normal test accessor deliberately hides the non-actionable
                        // loading state. Read that state only after the worker reaches the
                        // pause, and release the arbiter before any filesystem call.
                        std::filesystem::path observedPath;
                        {
                            std::scoped_lock lock(task._conflictArbiter.mutex);
                            const auto& loading = task._conflictArbiter.prompt;
                            if (loading.active && loading.metadataLoading && ! loading.buttonsPublishable)
                                observedPath = loading.destinationPath;
                        }
                        changedLeaf           = observedPath.filename();
                        interventionSucceeded = observedPath.parent_path() == destination && std::ranges::find(collisions, changedLeaf) != collisions.end() &&
                                                holds(observedPath, existingBytes) && SelfTest::WriteTextFile(observedPath, changedBytes) &&
                                                holds(observedPath, changedBytes);
                        changedWhileLoading   = true;
                        if (! interventionSucceeded)
                        {
                            AppendLog(L"Collected Copy could not edit the exact occupied destination during the metadata pause.");
                            task.RequestCancel();
                        }
                        ReleaseFileOpsConflictMetadataPauseForSelfTest();
                    }
                    const auto prompt = TryGetConflictPromptCopy(&task);
                    if (prompt && prompt->buttonsPublishable && ! prompt->metadataLoading && prompt->generation != answeredGeneration)
                    {
                        if (ShowsCollectionLimit(*prompt))
                            ++visibleNotices;
                        const auto leaf = std::filesystem::path(prompt->sourcePath).filename();
                        if (questions == 0u)
                        {
                            // Observe the limit before replying. Later Skip notes may evict
                            // the original notice from the bounded diagnostic history.
                            firstLimitNotices = countLimitNotices();
                            firstPromptSafe   = prompt->remainingQuestions == collisionCount && holds(destination / L"safe.txt", incomingBytes) &&
                                                task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u;
                            if (testAuthorityRelease)
                            {
                                // An open that denies delete sharing fails while replacement authority is retained.
                                wil::unique_hfile destinationProbe(CreateFileW((destination / collisions.front()).c_str(),
                                                                               FILE_READ_DATA | FILE_READ_ATTRIBUTES,
                                                                               FILE_SHARE_READ | FILE_SHARE_WRITE,
                                                                               nullptr,
                                                                               OPEN_EXISTING,
                                                                               FILE_ATTRIBUTE_NORMAL,
                                                                               nullptr));
                                interventionSucceeded = destinationProbe && leaf == collisions.front() && prompt->remainingQuestions == 0u &&
                                                        prompt->bucket == State::Task::ConflictBucket::SharingViolation &&
                                                        PromptHasAction(*prompt, Action::Retry) && ! PromptHasAction(*prompt, Action::RetryAllLocked);
                            }
                            else if (scenario == Scenario::ChangedDestination || scenario == Scenario::ChangedSource)
                            {
                                changedLeaf = leaf == collisions.front() ? collisions.back() : collisions.front();
                                interventionSucceeded =
                                    SelfTest::WriteTextFile((scenario == Scenario::ChangedSource ? source : destination) / changedLeaf, changedBytes);
                            }
                            else if (scenario == Scenario::OverwriteDestinationEditedWhileWaiting || scenario == Scenario::SkipAfterBothInputsChanged)
                            {
                                changedLeaf           = leaf;
                                interventionSucceeded = SelfTest::WriteTextFile(destination / changedLeaf, changedBytes);
                                if (scenario == Scenario::SkipAfterBothInputsChanged)
                                    interventionSucceeded = SelfTest::WriteTextFile(source / changedLeaf, changedBytes) && interventionSucceeded;
                            }
                            else if (testPublishedCancel)
                            {
                                changedLeaf = leaf;
                                publishedGate.Set(true);
                            }
                            else if (testObservedMetadata)
                            {
                                interventionSucceeded =
                                    interventionSucceeded && changedWhileLoading && leaf == changedLeaf && prompt->sourceMetadata.sizeKnown &&
                                    prompt->sourceMetadata.sizeBytes == incomingBytes.size() && prompt->destinationMetadata.sizeKnown &&
                                    prompt->destinationMetadata.sizeBytes == existingBytes.size() && holds(destination / changedLeaf, changedBytes);
                            }
                            else if ((testLateWriter || testSourceSwap) && ! lateWriterArmed)
                            {
                                changedLeaf           = leaf;
                                lateWriterArmed       = ioGate.Arm(true);
                                interventionSucceeded = lateWriterArmed;
                            }
                            else if (testCapDrain)
                            {
                                interventionSucceeded = prompt->bucket == State::Task::ConflictBucket::RegularFileExists &&
                                                        std::ranges::find(collisions, leaf) != collisions.end() && prompt->remainingQuestions == 0u;
                                changedLeaf           = leaf == collisions.front() ? collisions[1] : collisions.front();
                            }
                        }
                        else if (testCapDrain && questions == 1u)
                        {
                            uint64_t appliedSkips = 0u;
                            {
                                std::scoped_lock lock(task._conflictArbiter.mutex);
                                for (const auto& aggregate : task._conflictArbiter.cachedAggregates)
                                {
                                    if (const auto& decision = aggregate.record.acceptedDecision; decision && decision->action == Action::Skip)
                                        appliedSkips += decision->appliedCount;
                                }
                            }
                            // With only one spill file, all these applied skips must be queued work.
                            // Editing it now must not cause another attempt or a stale-source failure.
                            interventionSucceeded = interventionSucceeded && appliedSkips == recordLimit && leaf == unmatchedLeaf &&
                                                    prompt->bucket == State::Task::ConflictBucket::SharingViolation &&
                                                    ! PromptHasAction(*prompt, Action::RetryAllLocked) &&
                                                    SelfTest::WriteTextFile(source / changedLeaf, changedBytes);
                        }
                        else if (testPreset)
                            interventionSucceeded = false;
                        else if (scenario == Scenario::ChangedDestination)
                            changedDestinationAskedAgain = leaf == changedLeaf && prompt->remainingQuestions == 1u;
                        else if (continueAfterChange && questions == 1u)
                        {
                            changedLeaf           = leaf;
                            interventionSucceeded = SelfTest::WriteTextFile(source / changedLeaf, changedBytes) && interventionSucceeded;
                        }
                        else if (testLateLock && questions == 1u)
                        {
                            changedLeaf = leaf;
                            lateDestinationLock.reset(CreateFileW((destination / changedLeaf).c_str(),
                                                                  FILE_READ_DATA,
                                                                  FILE_SHARE_READ | FILE_SHARE_WRITE,
                                                                  nullptr,
                                                                  OPEN_EXISTING,
                                                                  FILE_ATTRIBUTE_NORMAL,
                                                                  nullptr));
                            interventionSucceeded = static_cast<bool>(lateDestinationLock);
                        }

                        Action wanted = Action::Skip;
                        switch (scenario)
                        {
                            case Scenario::Replace:
                            case Scenario::OverwriteBlocksLateWriter:
                            case Scenario::ContinueAfterChangedSource:
                            case Scenario::ContinueAfterLateDestinationLock:
                            case Scenario::SourceReplacedDuringTransfer:
                            case Scenario::CancelAfterDeferredPublication:
                            case Scenario::DestinationChangedBeforeQuestion:
                            case Scenario::OverwriteDestinationEditedWhileWaiting: wanted = Action::Overwrite; break;
                            case Scenario::ChangedDestination: wanted = questions == 0u ? Action::Overwrite : Action::Skip; break;
                            case Scenario::Cancel: wanted = Action::Cancel; break;
                            case Scenario::KeepBothWithoutDeleteSharing: wanted = Action::KeepBoth; break;
                            case Scenario::ChangedSource:
                            case Scenario::SkipWithoutDeleteSharing:
                            case Scenario::SkipAfterBothInputsChanged:
                            case Scenario::RecordLimit:
                            case Scenario::PathLimit:
                            case Scenario::ReleaseOverwriteAuthorityOnSourceLock:
                            case Scenario::PresetSkipAtScale:
                            case Scenario::CapSkipBeforeUnmatchedQuestion: break;
                        }
                        const Action choice   = PromptHasAction(*prompt, wanted) ? wanted : Action::Cancel;
                        interventionSucceeded = interventionSucceeded && choice == wanted;
                        const bool applyToAll = testLateLock ? questions == 1u
                                                             : questions == 0u && scenario != Scenario::Cancel && ! continueAfterChange &&
                                                                   ! testAuthorityRelease && ! testObservedMetadata && ! testPublishedCancel;
                        if (task.SubmitConflictDecision(prompt->generation, choice, applyToAll))
                        {
                            ++questions;
                            answeredGeneration = prompt->generation;
                        }
                    }
                    Sleep(2u);
                }
            });
            execution = task.ExecuteOperation();
        }
        task.CloseDiscovery();
        sourceLock.reset();
        const HRESULT finalHr = task.FinalizeTypedItemResults(execution);
        task._resultHr.store(finalHr, std::memory_order_release);
        const unsigned int expectedQuestions = testPreset                                                                 ? 0u
                                               : continueAfterChange                                                      ? 3u
                                               : scenario == Scenario::ChangedDestination || testLateLock || testCapDrain ? 2u
                                                                                                                          : 1u;
        bool passed = questions == expectedQuestions && interventionSucceeded && holds(destination / L"safe.txt", incomingBytes) &&
                      (expectsLimit || testAuthorityRelease || testPreset || firstPromptSafe) &&
                      (scenario != Scenario::ChangedDestination || changedDestinationAskedAgain) && (! testLateWriter || lateWriterBlocked);
        if (scenario == Scenario::ChangedSource)
        {
            std::scoped_lock lock(task._inFlightFilesMutex);
            const auto rows        = std::span(task._inFlightFiles).first(task._inFlightFileCount);
            const auto staleSource = (source / changedLeaf).native();
            passed                 = passed && std::ranges::any_of(rows, [&](const auto& entry) noexcept {
                return entry.sourcePath == staleSource && entry.explicitLifecycle && entry.terminal && ! entry.publicationCounted;
            });
        }
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        if (scenario == Scenario::Cancel)
            passed = passed && finalHr == HRESULT_FROM_WIN32(ERROR_CANCELLED) && summary.skippedWorkItemCount == 0u && summary.completedWorkItemCount == 1u &&
                     summary.stoppedByUser && summary.warningCount == 0u && summary.errorCount == 0u &&
                     summary.resultSummary == FormatStringResource(nullptr, IDS_FMT_FILEOPS_RESULT_CANCELED_COPIED_UNKNOWN_TOTAL, 1u, 0u);
        else if (testPublishedCancel)
            passed = passed && canceledAfterPublish && ! publishedGate.HasTimedOut() && finalHr == HRESULT_FROM_WIN32(ERROR_CANCELLED) &&
                     summary.completedWorkItemCount == 2u && summary.skippedWorkItemCount == 0u && summary.failedWorkItemCount == 0u &&
                     summary.indeterminateWorkItemCount == 0u && summary.stoppedByUser &&
                     summary.resultSummary == FormatStringResource(nullptr, IDS_FMT_FILEOPS_RESULT_CANCELED_COPIED_UNKNOWN_TOTAL, 2u, 0u);
        else if (scenario == Scenario::Replace || scenario == Scenario::KeepBothWithoutDeleteSharing || testLateWriter)
            passed = passed && finalHr == S_OK && summary.skippedWorkItemCount == 0u && summary.failedWorkItemCount == 0u;
        else if (continueAfterChange || testLateLock)
            passed = passed && finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && summary.completedWorkItemCount == 3u &&
                     summary.skippedWorkItemCount == 0u && summary.failedWorkItemCount == 1u;
        else if (scenario == Scenario::ChangedSource)
            passed = passed && FAILED(finalHr) && summary.failedWorkItemCount == 1u && summary.skippedWorkItemCount == 1u;
        else if (scenario == Scenario::OverwriteDestinationEditedWhileWaiting)
            passed = passed && FAILED(finalHr) && summary.failedWorkItemCount == 1u && summary.skippedWorkItemCount == 0u;
        else if (testObservedMetadata)
            passed = passed && FAILED(finalHr) && summary.completedWorkItemCount == 1u && summary.failedWorkItemCount == 1u &&
                     summary.skippedWorkItemCount == 0u && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u;
        else if (testSourceSwap)
            passed = passed && finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && summary.completedWorkItemCount == 1u && summary.failedWorkItemCount == 1u &&
                     summary.skippedWorkItemCount == 0u && holds(caseRoot / L"parked-source.txt", incomingBytes) &&
                     task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 2u;
        else if (scenario == Scenario::ChangedDestination)
            passed = passed && summary.failedWorkItemCount == 0u && summary.skippedWorkItemCount == 1u;
        else if (testAuthorityRelease)
            passed = passed && summary.failedWorkItemCount == 0u && summary.skippedWorkItemCount == 1u &&
                     task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u;
        else if (testCapDrain)
            passed = passed && summary.failedWorkItemCount == 0u && summary.skippedWorkItemCount == collisionCount + 1u &&
                     task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u && holds(source / unmatchedLeaf, incomingBytes) &&
                     GetFileAttributesW((destination / unmatchedLeaf).c_str()) == INVALID_FILE_ATTRIBUTES && GetLastError() == ERROR_FILE_NOT_FOUND;
        else if (testPreset)
            passed = passed && summary.failedWorkItemCount == 0u && summary.skippedWorkItemCount == collisionCount + 1u &&
                     task._perf.conflictPromptCount == 0u && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 0u;
        else
            passed = passed && summary.skippedWorkItemCount == collisionCount && summary.failedWorkItemCount == 0u;
        const bool sourceEdited =
            scenario == Scenario::ChangedSource || scenario == Scenario::SkipAfterBothInputsChanged || continueAfterChange || testSourceSwap || testCapDrain;
        const bool destinationEdited = scenario == Scenario::ChangedDestination || scenario == Scenario::OverwriteDestinationEditedWhileWaiting ||
                                       testObservedMetadata || scenario == Scenario::SkipAfterBothInputsChanged;
        const bool replaced =
            scenario == Scenario::Replace || scenario == Scenario::ChangedDestination || continueAfterChange || testLateWriter || testLateLock;
        for (const auto& leaf : collisions)
        {
            auto expectedSource = incomingBytes;
            if (sourceEdited && leaf == changedLeaf)
                expectedSource = testSourceSwap ? replacementSourceBytes : changedBytes;
            auto expectedDestination = replaced ? incomingBytes : existingBytes;
            if (testPublishedCancel && leaf == changedLeaf)
                expectedDestination = incomingBytes;
            if (destinationEdited && leaf == changedLeaf)
                expectedDestination = changedBytes;
            if ((continueAfterChange || testLateLock) && leaf == changedLeaf)
                expectedDestination = existingBytes;
            passed = passed && holds(source / leaf, expectedSource) && holds(destination / leaf, expectedDestination);
            if (scenario == Scenario::KeepBothWithoutDeleteSharing)
            {
                const auto keepBothLeaf = std::format(L"{} (2){}", leaf.stem().native(), leaf.extension().native());
                passed                  = passed && holds(destination / keepBothLeaf, incomingBytes);
            }
        }
        const auto retainedNotices = countLimitNotices();
        passed = passed && firstLimitNotices == (expectsLimit ? 1 : 0) && visibleNotices == (expectsLimit ? 1u : 0u) && retainedNotices <= firstLimitNotices;
        AppendLog(std::format(L"Collected Bridge Copy case {}: status=0x{:08X}, questions={}, independent before prompt={}, completed={}, skipped={}, "
                              L"failures={}, unknown={}, stopped={}, warnings={}, errors={}, capsAtPrompt={}, capsVisible={}, capsRetained={}, passed={}.",
                              static_cast<unsigned int>(scenario),
                              static_cast<unsigned long>(finalHr),
                              questions,
                              firstPromptSafe,
                              summary.completedWorkItemCount,
                              summary.skippedWorkItemCount,
                              summary.failedWorkItemCount,
                              summary.indeterminateWorkItemCount,
                              summary.stoppedByUser,
                              summary.warningCount,
                              summary.errorCount,
                              firstLimitNotices,
                              visibleNotices,
                              retainedNotices,
                              passed));
        allPassed = passed && allPassed;
    }
    // Let each independent fixture record its evidence even if an earlier assertion failed.
    const bool nested      = RunNestedCollectedBridgeCopySelfTest(fileOperations, localFileSystem, testRoot);
    const bool locked      = RunCollectedBridgeLockedCopySelfTest(fileOperations, localFileSystem, testRoot, includeDiskFull);
    const bool selection   = RunCollectedSelectedBridgeCopySelfTest(fileOperations, localFileSystem, testRoot);
    const bool shapes      = RunCollectedCopyShapeChecks(fileOperations, localFileSystem, testRoot);
    const bool nativeSkips = RunNativeFolderCopySkipReceiptsSelfTest(fileOperations, localFileSystem, testRoot);
    const bool halts       = includeDiskFull && RunCollectedCopyDestinationHaltSelfTest(fileOperations, localFileSystem, testRoot);
    const bool paired      = RunLocalFolderCopyRouteComparison(fileOperations, localFileSystem, testRoot);
    AppendLog(std::format(
        L"Collected Copy checks: cases={}, nested={}, locked={}, selection={}, shapes={}, native folder skips={}, destination halts={}, Local folder pair={}.",
        allPassed,
        nested,
        locked,
        selection,
        shapes,
        nativeSkips,
        includeDiskFull ? (halts ? L"passed" : L"failed") : L"deferred",
        paired));
    return allPassed && nested && locked && selection && shapes && nativeSkips && (! includeDiskFull || halts) && paired;
}

// I63 B6.5 (D-13): four pairs drive each preset against same-size/equal-time, older, newer and different-size files.
// Ask preserves both items' facts on Issues (B3.3). Replace older replaces just the older destination and asks about the other three.
[[nodiscard]] bool RunFileOperationPresetCollisionPolicySelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                 const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                 const std::filesystem::path& testRoot) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    using Preset = FileOperations::PresetCollisionPolicy;
    wil::com_ptr<IFileSystemIO> io;
    const auto root = testRoot / L"preset-collision-policy";
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });

    enum class CollisionPair : uint8_t
    {
        SameSizeAndDate,
        DestinationOlder, // same size; the incoming file is newer
        DestinationNewer, // same size; the incoming file is older
        OtherSize,        // same date; the existing file is larger
    };
    static constexpr std::array kPairs{
        CollisionPair::SameSizeAndDate, CollisionPair::DestinationOlder, CollisionPair::DestinationNewer, CollisionPair::OtherSize};
    struct Scenario final
    {
        const wchar_t* name = L"";
        Preset preset       = Preset::Ask;
        std::optional<CollisionPair> singlePair{};
        bool nativeCopy = false;
    };
    static constexpr std::array kScenarios{
        Scenario{L"ask", Preset::Ask},
        Scenario{L"skip", Preset::Skip},
        Scenario{L"replace-older", Preset::ReplaceOlder},
        Scenario{L"keep-both", Preset::KeepBoth},
        Scenario{L"single-ask-same", Preset::Ask, CollisionPair::SameSizeAndDate},
        Scenario{L"single-ask-older", Preset::Ask, CollisionPair::DestinationOlder},
        Scenario{L"single-replace-older", Preset::ReplaceOlder, CollisionPair::DestinationOlder},
        Scenario{L"single-native-replace-older", Preset::ReplaceOlder, CollisionPair::DestinationOlder, true},
    };
    constexpr uint64_t kBaseTicks = 133'500'000'000'000'000ull;
    constexpr uint64_t kDayTicks  = 864'000'000'000ull;
    const auto setLastWriteTime   = [](const std::filesystem::path& path, uint64_t ticks) noexcept
    {
        const wil::unique_hfile file(CreateFileW(path.c_str(),
                                                 FILE_WRITE_ATTRIBUTES,
                                                 FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                 nullptr,
                                                 OPEN_EXISTING,
                                                 FILE_ATTRIBUTE_NORMAL,
                                                 nullptr));
        FILETIME time{};
        time.dwLowDateTime  = static_cast<DWORD>(ticks & 0xFFFF'FFFFull);
        time.dwHighDateTime = static_cast<DWORD>(ticks >> 32u);
        return file.is_valid() && SetFileTime(file.get(), nullptr, nullptr, &time) != FALSE;
    };
    const std::string sourceBytes(64u, 's');
    const std::string sameSizeBytes(64u, 'd');
    const std::string otherSizeBytes(96u, 'd');

    bool passed            = true;
    unsigned int caseIndex = 0u;
    for (const Scenario& scenario : kScenarios)
    {
        const auto caseRoot          = root / std::format(L"case-{}", caseIndex++);
        const auto sourceFolder      = caseRoot / L"source";
        const auto destinationFolder = caseRoot / L"destination";
        if (! RecreateEmptyDirectory(sourceFolder) || ! RecreateEmptyDirectory(destinationFolder))
            return false;
        std::span<const CollisionPair> pairs(kPairs);
        if (scenario.singlePair)
            pairs = pairs.subspan(static_cast<size_t>(*scenario.singlePair), 1u);
        std::vector<std::filesystem::path> sources;
        for (size_t index = 0u; index < pairs.size(); ++index)
        {
            const CollisionPair pair        = pairs[index];
            const auto source               = sourceFolder / std::format(L"track-{:02}.bin", index);
            const auto destination          = destinationFolder / source.filename();
            const uint64_t destinationTicks = pair == CollisionPair::DestinationOlder   ? kBaseTicks - kDayTicks
                                              : pair == CollisionPair::DestinationNewer ? kBaseTicks + kDayTicks
                                                                                        : kBaseTicks;
            if (! WriteFileTextFsIo(io, source, sourceBytes) ||
                ! WriteFileTextFsIo(io, destination, pair == CollisionPair::OtherSize ? otherSizeBytes : sameSizeBytes) ||
                ! setLastWriteTime(source, kBaseTicks) || ! setLastWriteTime(destination, destinationTicks))
                return false;
            sources.push_back(source);
        }

        FileOperations::QualifiedEndpoint endpoint{
            .pluginId               = L"builtin/file-system",
            .instanceId             = L"host/default",
            .profileId              = L"local",
            .rootId                 = L"local-test-volume",
            .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
            .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
        };
        endpoint.verificationHostReadback = true;
        FileOperations::TransferPlan transfer{};
        transfer.intent              = FileOperations::TransferIntent::Copy;
        transfer.strategy            = FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint      = endpoint;
        transfer.destinationEndpoint = endpoint;
        for (const auto& source : sources)
            transfer.selectedItems.emplace_back().providerPath = source.native();
        transfer.destination.providerFolderPath = destinationFolder.native();
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._taskId                = 0x7E57'B605'0000'0000ull + caseIndex;
        task._operation             = FILESYSTEM_COPY;
        task._executionMode         = State::ExecutionMode::PerItem;
        task._fileSystem            = localFileSystem;
        task._sourcePluginId        = endpoint.pluginId;
        task._sourcePluginShortId   = L"file";
        task._sourceInstanceContext = endpoint.instanceId;
        task._perItemMaxConcurrency = 1u;
        for (const auto& source : sources)
        {
            task._sourcePaths.push_back(source);
            task._sourcePathAttributesHint.push_back(GetFileAttributesW(source.c_str()));
        }
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = scenario.nativeCopy ? wil::com_ptr<IFileSystem>{} : localFileSystem,
                                        .folder          = destinationFolder,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        task.SeedPresetCollisionPolicy(scenario.preset);
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;

        // Direct execution bypasses ThreadMain. Open one scope per selected root
        // so the native replacement receipt can be joined to the exact file.
        task.BeginDiscovery();
        // Every question that is still asked is answered Skip; a question without Skip is answered Cancel so the case
        // cannot hang.
        std::atomic<unsigned int> answered{0u};
        std::atomic<bool> skipOffered{true};
        std::atomic<bool> singleMenuCorrect{true};
        HRESULT executeHr = E_PENDING;
        {
            const std::jthread responder([&](const std::stop_token stop) noexcept
            {
                uint64_t answeredGeneration = 0u;
                while (! stop.stop_requested())
                {
                    if (const auto prompt = TryGetConflictPromptCopy(&task);
                        prompt.has_value() && prompt->generation != answeredGeneration && ! prompt->metadataLoading && prompt->buttonsPublishable)
                    {
                        const auto offeredEnd = prompt->actions.begin() + static_cast<std::ptrdiff_t>(prompt->actionCount);
                        const bool offered    = std::find(prompt->actions.begin(), offeredEnd, Action::Skip) != offeredEnd;
                        if (! offered)
                            skipOffered.store(false, std::memory_order_release);
                        if (scenario.singlePair && (! PromptHasAction(*prompt, Action::Overwrite) || ! PromptHasAction(*prompt, Action::KeepBoth) ||
                                                    ! PromptHasAction(*prompt, Action::Cancel) || ! prompt->applyToAllEligible ||
                                                    PromptHasAction(*prompt, Action::SkipSameSizeAndDate) || PromptHasAction(*prompt, Action::ReplaceOlder) ||
                                                    PromptHasAction(*prompt, Action::ReplaceNewer) || PromptHasAction(*prompt, Action::ReplaceSmaller) ||
                                                    PromptHasAction(*prompt, Action::ReplaceLarger)))
                            singleMenuCorrect.store(false, std::memory_order_release);
                        if (task.SubmitConflictDecision(prompt->generation, offered ? Action::Skip : Action::Cancel, false))
                        {
                            answeredGeneration = prompt->generation;
                            answered.fetch_add(1u, std::memory_order_acq_rel);
                        }
                    }
                    Sleep(2);
                }
            });
            executeHr = task.ExecuteOperation();
        }
        task.CloseDiscovery();
        const HRESULT finalHr = task.FinalizeTypedItemResults(executeHr);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);

        size_t expectedPrompts  = 0u;
        size_t expectedReplaced = 0u;
        size_t expectedSkipped  = 0u;
        size_t expectedKeptBoth = 0u;
        bool bytesMatch         = true;
        for (size_t index = 0u; index < pairs.size(); ++index)
        {
            const CollisionPair pair = pairs[index];
            const bool replaced      = scenario.preset == Preset::ReplaceOlder && pair == CollisionPair::DestinationOlder;
            const bool keptBoth      = scenario.preset == Preset::KeepBoth;
            const bool asked         = scenario.preset == Preset::Ask || (scenario.preset == Preset::ReplaceOlder && ! replaced);
            expectedPrompts += asked ? 1u : 0u;
            expectedReplaced += replaced ? 1u : 0u;
            expectedKeptBoth += keptBoth ? 1u : 0u;
            expectedSkipped += (! replaced && ! keptBoth) ? 1u : 0u;
            std::string actualSource;
            std::string actualDestination;
            const std::string& destinationBefore = pair == CollisionPair::OtherSize ? otherSizeBytes : sameSizeBytes;
            bytesMatch                           = bytesMatch && ReadFileTextFsIo(io, sources[index], actualSource) && actualSource == sourceBytes &&
                                                   ReadFileTextFsIo(io, destinationFolder / sources[index].filename(), actualDestination) &&
                                                   actualDestination == (replaced ? sourceBytes : destinationBefore);
        }
        size_t destinationEntries = 0u;
        size_t keptBothEntries    = 0u;
        size_t leftoverEntries    = 0u;
        std::error_code error;
        for (std::filesystem::directory_iterator it(destinationFolder, error), end; ! error && it != end; it.increment(error))
        {
            ++destinationEntries;
            const std::wstring leaf = it->path().filename().native();
            if (FileOperationArtifacts::HasPossibleArtifactName(leaf))
            {
                ++leftoverEntries;
                continue;
            }
            const bool original =
                std::ranges::any_of(sources, [&leaf](const std::filesystem::path& source) noexcept { return source.filename().native() == leaf; });
            std::string bytes;
            if (! original && ReadFileTextFsIo(io, it->path(), bytes) && bytes == sourceBytes)
                ++keptBothEntries;
        }
        // I63 B3.3: an asked collision keeps both items' facts on its Issues records (the question and the answer).
        size_t factRecords = 0u;
        for (const auto& entry : summary.issueDiagnostics)
        {
            if (! entry.conflictPrompt.has_value() || ! entry.conflictPrompt->itemFacts.has_value())
                continue;
            const auto& observed = entry.conflictPrompt->itemFacts.value();
            if (observed.source.sizeKnown && observed.source.sizeBytes == sourceBytes.size() && observed.destination.sizeKnown &&
                observed.source.lastWriteTime == static_cast<__int64>(kBaseTicks))
                ++factRecords;
        }
        const bool seeded            = task._conflictArbiter.presetPolicy == scenario.preset &&
                                       (task._conflictArbiter.PolicyGeneration(State::Task::ConflictArbiter::Policy::ReplaceOlder) ==
                                        State::Task::ConflictArbiter::kPresetPolicyGeneration) == (scenario.preset == Preset::ReplaceOlder);
        const bool prompts           = skipOffered.load(std::memory_order_acquire) && singleMenuCorrect.load(std::memory_order_acquire) &&
                                       answered.load(std::memory_order_acquire) == expectedPrompts && task._perf.conflictPromptCount == expectedPrompts;
        const auto& accepted         = summary.issueDiagnostics;
        const uint64_t replacedOlder = CountTestPolicyApplications(accepted, task._taskId, Action::ReplaceOlder);
        const bool counts  = summary.skippedItemCount == expectedSkipped && summary.publishedItemCount == expectedReplaced + expectedKeptBoth &&
                             summary.failedItemCount == 0u && CountTestPolicyApplications(accepted, task._taskId, Action::SkipSameSizeAndDate) == 0u &&
                             replacedOlder == expectedReplaced && summary.confirmedOlderReplacementCount == expectedReplaced;
        const bool entries = destinationEntries == pairs.size() + expectedKeptBoth && keptBothEntries == expectedKeptBoth && leftoverEntries == 0u;
        const bool facts   = scenario.preset != Preset::Ask || factRecords >= pairs.size();
        const bool route =
            ! scenario.nativeCopy ||
            (task._perf.bridgeStageCreateCount.load() == 0u && task._sourceItemResultBuilders.size() == 1u && task._sourceItemResultBuilders.front().terminal &&
             task._sourceItemResultBuilders.front().terminal->walkedOutcomes && task._sourceItemResultBuilders.front().terminal->walkedOutcomes->selectedFile &&
             task._sourceItemResultBuilders.front().terminal->walkedOutcomes->completed == 1u);
        const bool matches = seeded && prompts && counts && entries && facts && bytesMatch && route && executeHr != HRESULT_FROM_WIN32(ERROR_CANCELLED);
        AppendLog(std::format(L"Preset collision policy {}: execute=0x{:08X} final=0x{:08X} prompts={}/{} skipOffered={} skipped={}/{} published={}/{} "
                              L"olderRules={} confirmedOlder={} route={} stages={} callbacks={} failed={} entries={} keptBoth={} leftovers={} factRecords={} "
                              L"seeded={} bytes={} passed={}",
                              scenario.name,
                              static_cast<unsigned long>(executeHr),
                              static_cast<unsigned long>(finalHr),
                              answered.load(std::memory_order_acquire),
                              expectedPrompts,
                              skipOffered.load(std::memory_order_acquire),
                              summary.skippedItemCount,
                              expectedSkipped,
                              summary.publishedItemCount,
                              expectedReplaced + expectedKeptBoth,
                              replacedOlder,
                              summary.confirmedOlderReplacementCount,
                              route,
                              task._perf.bridgeStageCreateCount.load(),
                              task._perf.fileWorkCallbackCount.load(),
                              summary.failedItemCount,
                              destinationEntries,
                              keptBothEntries,
                              leftoverEntries,
                              factRecords,
                              seeded,
                              bytesMatch,
                              matches));
        passed = matches && passed;
    }
    return passed;
}

// I63 B3.3: the retained comparison renders the decision's own lines, and the Issues projection keeps them on the row its
// question and its answer share, in either arrival order.
[[nodiscard]] bool RunFileOperationConflictObservedFactsSelfTest() noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Collision facts on the Issues row: {}", reason));
        return false;
    };
    constexpr __int64 kNewer = 133'500'000'000'000'000ll;
    constexpr __int64 kOlder = 133'400'000'000'000'000ll;
    FileOperations::ConflictObservedComparison observed{};
    observed.source      = {.sizeKnown = true, .sizeBytes = 2'048u, .lastWriteTime = kNewer};
    observed.destination = {.sizeKnown = true, .sizeBytes = 1'024u, .lastWriteTime = kOlder};
    observed.comparison  = FileOperations::CompareConflictItems(true, 2'048u, kNewer, true, 1'024u, kOlder);
    FileOperations::ConflictPromptTextFacts facts{};
    facts.operation       = FILESYSTEM_COPY;
    facts.bucket          = static_cast<uint8_t>(FileOperations::ConflictClass::RegularFileExists);
    facts.sourceItem      = {.available = true, .isDirectory = false, .sizeKnown = true, .sizeBytes = 2'048u, .lastWriteTime = kNewer};
    facts.destinationItem = {.available = true, .isDirectory = false, .sizeKnown = true, .sizeBytes = 1'024u, .lastWriteTime = kOlder};
    facts.dateRelation    = static_cast<uint8_t>(observed.comparison.date);
    facts.sizeRelation    = static_cast<uint8_t>(observed.comparison.size);
    const FileOperations::ConflictObservedTexts differ = FileOperations::BuildConflictObservedTexts(FILESYSTEM_COPY, observed);
    if (differ.source.empty() || differ.destination.empty() || differ.source != FileOperations::BuildConflictPromptItemText(facts, false) ||
        differ.destination != FileOperations::BuildConflictPromptItemText(facts, true) || ! differ.summary.empty())
        return reject(L"the role lines differ from the decision's");
    observed.destination                             = observed.source;
    observed.comparison                              = FileOperations::CompareConflictItems(true, 2'048u, kNewer, true, 2'048u, kNewer);
    const FileOperations::ConflictObservedTexts same = FileOperations::BuildConflictObservedTexts(FILESYSTEM_COPY, observed);
    if (same.summary != LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_CMP_SAME_SIZE_AND_DATE))
        return reject(L"equal size and date did not read as one summary line");

    using Diagnostic = FolderWindow::FileOperationState::TaskDiagnosticEntry;
    Diagnostic question{};
    question.localTime                 = SYSTEMTIME{2026, 11, 3, 11, 9, 30, 0, 0};
    question.taskId                    = 31u;
    question.operation                 = FILESYSTEM_COPY;
    question.severity                  = FolderWindow::FileOperationState::DiagnosticSeverity::Info;
    question.status                    = HRESULT_FROM_WIN32(ERROR_FILE_EXISTS);
    question.category                  = L"item.conflict.prompt";
    question.message                   = L"Conflict prompt shown for item.";
    question.conflictPrompt            = FileOperations::ConflictPromptObservation{9u, FileOperations::ConflictClass::RegularFileExists, 0u};
    question.conflictPrompt->itemFacts = observed;
    Diagnostic answer                  = question;
    answer.category                    = L"item.conflict.accepted";
    answer.acceptedDecision            = FileOperations::AcceptedConflictDecision{.taskId           = question.taskId,
                                                                                  .promptGeneration = 9u,
                                                                                  .sourceItemIndex  = 0u,
                                                                                  .action           = FileOperations::ConflictAction::Skip,
                                                                                  .scope            = {.bucket = FileOperations::ConflictClass::RegularFileExists}};
    FileOperationsIssues::Text labels{};
    labels.infoSeverity      = L"Information";
    labels.unknownDecision   = L"Unknown decision";
    labels.automaticDecision = L"Automatic";
    labels.unknownResult     = L"Unknown result";
    labels.completedResult   = L"Completed";
    labels.skippedResult     = L"Skipped";
    labels.canceledResult    = L"Canceled";
    labels.failedResult      = L"Failed";
    for (const bool answerFirst : {false, true})
    {
        std::array<FileOperationsIssues::Observation, 2u> observations{};
        for (auto& observation : observations)
        {
            observation.timeText      = L"2026-11-11 09:30:00.000";
            observation.operationText = L"Copy";
            observation.statusText    = L"0x80070050";
        }
        auto& questionObservation                = observations[answerFirst ? 1u : 0u];
        auto& answerObservation                  = observations[answerFirst ? 0u : 1u];
        questionObservation.issue                = &question;
        questionObservation.sourceFactsText      = same.source;
        questionObservation.destinationFactsText = same.destination;
        questionObservation.comparisonText       = same.summary;
        answerObservation.issue                  = &answer;
        answerObservation.formattedDecisionText  = L"Skip";
        FileOperationsIssues::Projection projection;
        if (! projection.Update(observations, labels, 1u) || projection.Rows().size() != 1u)
            return reject(L"the question and its answer did not join one row");
        const auto& row = projection.Rows().front();
        if (row.sourceFactsText != same.source || row.destinationFactsText != same.destination || row.comparisonText != same.summary || ! row.hasConflictFacts)
            return reject(answerFirst ? L"the row lost the facts when the answer arrived first" : L"the row lost the facts when the answer joined it");
    }
    return true;
}

// I63 B1.5: a folder onto an existing folder at a location that opens items but cannot identify them. The two folders
// merge, as at a location that identifies its items: the folder itself raises no decision, and each child that
// collides raises its own (answered Skip here). A Copy merges and copies the new child; a Move merges too, keeps a
// source folder that still holds a skipped child (not an Error) and removes one the merge emptied. A destination
// folder that is a link stays refused before anything is touched.
[[nodiscard]] bool RunFileOperationIdentityLessFolderMergeSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                   const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                   const std::filesystem::path& testRoot) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    wil::com_ptr<IFileSystemIO> io;
    const auto root = testRoot / L"identity-less-folder-merge";
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    enum class Shape : uint8_t
    {
        CopyMergeSkip, // Copy: one child collides and is skipped, the other child is new
        MoveMergeSkip, // the same as a Move: the source folder keeps the skipped child
        MoveMergeNew,  // Move: no child collides, so the merge empties the source folder
        MoveOntoLink,  // Move: the existing destination folder is a link
    };
    struct Scenario final
    {
        const wchar_t* name = L"";
        Shape shape         = Shape::CopyMergeSkip;
    };
    static constexpr std::array kScenarios{
        Scenario{L"copy-merge-skip", Shape::CopyMergeSkip},
        Scenario{L"move-merge-skip", Shape::MoveMergeSkip},
        Scenario{L"move-merge-new", Shape::MoveMergeNew},
        Scenario{L"move-onto-link", Shape::MoveOntoLink},
    };
    const std::string sourceBytes(73u, 's');
    const std::string existingBytes(149u, 'd');
    const std::filesystem::path firstTrack(L"track-01.bin");
    const std::filesystem::path secondTrack(L"track-02.bin");
    const std::filesystem::path cover(L"cover.bin");
    const auto holds = [&io](const std::filesystem::path& path, const std::string& expected) noexcept
    {
        std::string actual;
        return ReadFileTextFsIo(io, path, actual) && actual == expected;
    };
    const auto absent = [](const std::filesystem::path& path) noexcept
    {
        std::error_code existsError;
        return ! std::filesystem::exists(path, existsError) && ! existsError;
    };
    const auto countEntries = [](const std::filesystem::path& folder, size_t& artifactEntries) noexcept
    {
        size_t listed   = 0u;
        artifactEntries = 0u;
        std::error_code listError;
        for (std::filesystem::directory_iterator it(folder, listError), end; ! listError && it != end; it.increment(listError))
        {
            ++listed;
            if (FileOperationArtifacts::HasPossibleArtifactName(it->path().filename().native()))
                ++artifactEntries;
        }
        return listed;
    };

    bool passed            = true;
    unsigned int caseIndex = 0u;
    for (const Scenario& scenario : kScenarios)
    {
        const bool move              = scenario.shape != Shape::CopyMergeSkip;
        const bool collides          = scenario.shape == Shape::CopyMergeSkip || scenario.shape == Shape::MoveMergeSkip;
        const bool ontoLink          = scenario.shape == Shape::MoveOntoLink;
        const auto caseRoot          = root / std::format(L"case-{}", caseIndex++);
        const auto sourceFolder      = caseRoot / L"source" / L"album";
        const auto destinationFolder = caseRoot / L"destination";
        const auto mergedFolder      = destinationFolder / sourceFolder.filename();
        const auto linkTarget        = caseRoot / L"elsewhere";
        if (! RecreateEmptyDirectory(sourceFolder) || ! RecreateEmptyDirectory(destinationFolder) ||
            ! WriteFileTextFsIo(io, sourceFolder / firstTrack, sourceBytes) || ! WriteFileTextFsIo(io, sourceFolder / secondTrack, sourceBytes))
            return false;
        if (ontoLink)
        {
            // The junction and its target both lie inside this case's sandbox folder.
            if (! RecreateEmptyDirectory(linkTarget) || ! TryCreateJunction(mergedFolder, linkTarget))
                return false;
        }
        else if (! RecreateEmptyDirectory(mergedFolder) || ! WriteFileTextFsIo(io, mergedFolder / (collides ? firstTrack : cover), existingBytes))
        {
            return false;
        }
        // The whole destination folder cannot identify its items (a share without file IDs); the source can.
        RedSalamander::TestSupport::ScopedEnvironmentVariable identitySupport(kSelfTestEnvBindIdentityUnsupportedPath, destinationFolder.native());
        FileOperations::QualifiedEndpoint endpoint{
            .pluginId               = L"builtin/file-system",
            .instanceId             = L"host/default",
            .profileId              = L"local",
            .rootId                 = L"local-test-volume",
            .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
            .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
        };
        // The Local destination proves what it publishes; the merge route requires that proof.
        endpoint.verificationHostReadback = true;
        FileOperations::TransferPlan transfer{};
        transfer.intent                         = move ? FileOperations::TransferIntent::Move : FileOperations::TransferIntent::Copy;
        transfer.strategy                       = move ? FileOperations::OperationStrategy::Managed : FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.selectedItems                  = {{.providerPath = sourceFolder.native()}};
        transfer.destination.providerFolderPath = destinationFolder.native();
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._operation                = move ? FILESYSTEM_MOVE : FILESYSTEM_COPY;
        task._executionMode            = State::ExecutionMode::PerItem;
        task._fileSystem               = localFileSystem;
        task._sourcePaths              = {sourceFolder};
        task._sourcePluginId           = endpoint.pluginId;
        task._sourcePluginShortId      = L"file";
        task._sourceInstanceContext    = endpoint.instanceId;
        task._sourcePathAttributesHint = {GetFileAttributesW(sourceFolder.c_str())};
        task._perItemMaxConcurrency    = 1u;
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationFolder,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (FAILED(task.PrepareMutationInterlockScopes()))
            return false;

        // The executor blocks on each decision: answer from a second thread. Every decision is a colliding child's and
        // is answered Skip; a decision that does not offer Skip is answered Cancel so the case cannot hang.
        std::atomic<unsigned int> answered{0u};
        std::atomic<bool> skipOffered{true};
        HRESULT executeHr = E_PENDING;
        {
            const std::jthread responder([&](const std::stop_token stop) noexcept
            {
                uint64_t answeredGeneration = 0u;
                while (! stop.stop_requested())
                {
                    if (const auto prompt = TryGetConflictPromptCopy(&task);
                        prompt.has_value() && prompt->generation != answeredGeneration && ! prompt->metadataLoading && prompt->buttonsPublishable)
                    {
                        const auto offeredEnd = prompt->actions.begin() + static_cast<std::ptrdiff_t>(prompt->actionCount);
                        const bool offered    = std::find(prompt->actions.begin(), offeredEnd, Action::Skip) != offeredEnd;
                        if (! offered)
                            skipOffered.store(false, std::memory_order_release);
                        if (task.SubmitConflictDecision(prompt->generation, offered ? Action::Skip : Action::Cancel, false))
                        {
                            answeredGeneration = prompt->generation;
                            answered.fetch_add(1u, std::memory_order_acq_rel);
                        }
                    }
                    Sleep(2);
                }
            });
            executeHr = task.ExecuteOperation();
        }
        const HRESULT finalHr = task.FinalizeTypedItemResults(executeHr);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        const auto& item   = task._sourceItemResultBuilders.front().terminal;

        size_t mergedArtifacts      = 0u;
        const size_t mergedEntries  = countEntries(ontoLink ? linkTarget : mergedFolder, mergedArtifacts);
        const unsigned int prompts  = answered.load(std::memory_order_acquire);
        const bool sourceFirstKept  = holds(sourceFolder / firstTrack, sourceBytes);
        const bool sourceSecondKept = holds(sourceFolder / secondTrack, sourceBytes);
        bool outcome                = false;
        switch (scenario.shape)
        {
            case Shape::CopyMergeSkip:
                // Merged: the existing child keeps its bytes, the new child is copied, the source is untouched.
                outcome = prompts == 1u && sourceFirstKept && sourceSecondKept && holds(mergedFolder / firstTrack, existingBytes) &&
                          holds(mergedFolder / secondTrack, sourceBytes) && mergedEntries == 2u && summary.failedItemCount == 0u;
                break;
            case Shape::MoveMergeSkip:
                // Merged: the new child moved; the skipped child and its source folder stay, and the item is no Error.
                outcome = prompts == 1u && sourceFirstKept && absent(sourceFolder / secondTrack) && holds(mergedFolder / firstTrack, existingBytes) &&
                          holds(mergedFolder / secondTrack, sourceBytes) && mergedEntries == 2u && summary.failedItemCount == 0u && item.has_value() &&
                          item->completion != FileOperations::ItemCompletion::Failed && item->sourceDisposition == FileOperations::SourceDisposition::Retained;
                break;
            case Shape::MoveMergeNew:
                // Merged without a question: both children moved and the emptied source folder is gone.
                outcome = prompts == 0u && absent(sourceFolder) && holds(mergedFolder / cover, existingBytes) &&
                          holds(mergedFolder / firstTrack, sourceBytes) && holds(mergedFolder / secondTrack, sourceBytes) && mergedEntries == 3u &&
                          summary.failedItemCount == 0u && summary.removedSourceCount == 1u && SUCCEEDED(finalHr);
                break;
            case Shape::MoveOntoLink:
            {
                // Refused before anything is touched: the link and its empty target stay, the source keeps both children.
                const DWORD linkAttributes = GetFileAttributesW(mergedFolder.c_str());
                outcome = prompts == 0u && executeHr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) && sourceFirstKept && sourceSecondKept && mergedEntries == 0u &&
                          linkAttributes != INVALID_FILE_ATTRIBUTES && (linkAttributes & FILE_ATTRIBUTE_REPARSE_POINT) != 0u &&
                          summary.publishedItemCount == 0u && summary.removedSourceCount == 0u;
                break;
            }
        }
        const bool matches =
            outcome && skipOffered.load(std::memory_order_acquire) && mergedArtifacts == 0u && executeHr != HRESULT_FROM_WIN32(ERROR_CANCELLED);
        AppendLog(std::format(L"Identity-less folder merge {}: execute=0x{:08X} final=0x{:08X} prompts={} skipOffered={} sourceFirstKept={} "
                              L"sourceSecondKept={} entries={} artifacts={} published={} removed={} retained={} failed={} passed={}",
                              scenario.name,
                              static_cast<unsigned long>(executeHr),
                              static_cast<unsigned long>(finalHr),
                              prompts,
                              skipOffered.load(std::memory_order_acquire),
                              sourceFirstKept,
                              sourceSecondKept,
                              mergedEntries,
                              mergedArtifacts,
                              summary.publishedItemCount,
                              summary.removedSourceCount,
                              summary.retainedSourceCount,
                              summary.failedItemCount,
                              matches));
        passed = matches && passed;
    }
    return passed;
}

// I63 B7: a Managed Move whose source is at a location that opens items but cannot identify them. The bridge has the
// provider read the source's facts before the copy opens it, and removes the source by name after the destination's
// publication proof only while those facts are unchanged; otherwise the source is kept and the item reports "Copied;
// source kept", which is not an Error. A source folder is removed only when the Move emptied it. A source carrying an
// alternate data stream is kept, because this route does not copy streams. A source whose open fails keeps its
// refusal. Where an existing destination file is replaced, at an ordinary destination or at one that cannot identify
// items either, the same-file probe answers before the source is removed. A collision answered Skip keeps both files.
// A source that is the destination file itself under another name (a junction) is never removed.
// Copy handles a plain source normally, and refuses a source with a named stream or Mark of the Web before staging.
[[nodiscard]] bool RunFileOperationIdentityLessSourceMoveSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                  const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                  const std::filesystem::path& testRoot) noexcept
{
    using State  = FolderWindow::FileOperationState;
    using Action = State::Task::ConflictAction;
    wil::com_ptr<IFileSystemIO> io;
    const auto root = testRoot / L"identity-less-source-move";
    if (! localFileSystem || ! localFileSystem.try_query_to(io.put()) || ! RecreateEmptyDirectory(root))
        return false;
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    // The cleanup pause is process-wide: it never stays armed after this test.
    const auto disarmPause = wil::scope_exit([]() noexcept
    {
        ReleaseFileOpsBridgeMoveSourceCleanupPauseForSelfTest();
        SetFileOpsBridgeMoveSourceCleanupPauseForSelfTest(false);
    });
    enum class Shape : uint8_t
    {
        FileUnchanged,           // removed after the publication proof
        FileChanged,             // grows between the copy and its removal: kept
        CancelBoundCleanup,      // published but canceled before opening the exact deletion
        CancelByNameCleanup,     // published but canceled before deleting by checked facts
        FileWithStream,          // carries an alternate data stream this route does not copy: kept
        CopyPlain,               // by-name Copy of the ordinary data stream succeeds
        CopyWithStream,          // by-name Copy cannot preserve a named stream: no publication
        CopyWithMarker,          // by-name Copy cannot preserve Mark of the Web: no publication
        FileOpenFails,           // the location refuses the open: the refusal stays
        FolderEmptied,           // a folder the Move empties: removed
        FolderGainsItem,         // a folder that gains an item before its removal: kept with that item
        ReplaceWithoutIds,       // the destination cannot identify items either and holds another file: Replace, probe, removed
        ReplaceWithoutIdsLong,   // the same corroboration beyond MAX_PATH
        PreauthorizedWithoutIds, // ALLOW_OVERWRITE still obtains observed-facts consent when binding is unsupported
        ReplaceWithIds,          // an ordinary destination holds another file: Replace, probe, removed
        SkipExisting,            // the same collision answered Skip: both files stay
        SameFileTwoNames,        // the source folder is a junction to the destination folder: one file, two names; never removed
        SharingUnenforced,       // Replace where the location does not enforce sharing: the probe cannot answer, so the source is kept
    };
    struct Scenario final
    {
        const wchar_t* name = L"";
        Shape shape         = Shape::FileUnchanged;
    };
    static constexpr std::array kScenarios{
        Scenario{L"file-unchanged", Shape::FileUnchanged},
        Scenario{L"file-changed", Shape::FileChanged},
        Scenario{L"cancel-bound-cleanup", Shape::CancelBoundCleanup},
        Scenario{L"cancel-by-name-cleanup", Shape::CancelByNameCleanup},
        Scenario{L"file-with-stream", Shape::FileWithStream},
        Scenario{L"copy-plain", Shape::CopyPlain},
        Scenario{L"copy-with-stream", Shape::CopyWithStream},
        Scenario{L"copy-with-marker", Shape::CopyWithMarker},
        Scenario{L"file-open-fails", Shape::FileOpenFails},
        Scenario{L"folder-emptied", Shape::FolderEmptied},
        Scenario{L"folder-gains-item", Shape::FolderGainsItem},
        Scenario{L"replace-without-ids", Shape::ReplaceWithoutIds},
        Scenario{L"replace-without-ids-long", Shape::ReplaceWithoutIdsLong},
        Scenario{L"preauthorized-without-ids", Shape::PreauthorizedWithoutIds},
        Scenario{L"replace-with-ids", Shape::ReplaceWithIds},
        Scenario{L"skip-existing", Shape::SkipExisting},
        Scenario{L"same-file-two-names", Shape::SameFileTwoNames},
        Scenario{L"sharing-unenforced", Shape::SharingUnenforced},
    };
    const std::string sourceBytes(97u, 's');
    const std::string occupantBytes(131u, 'd');
    const std::string appendedBytes(29u, 'a');
    const auto holds = [&io](const std::filesystem::path& path, const std::string& expected) noexcept
    {
        std::string actual;
        return ReadFileTextFsIo(io, path, actual) && actual == expected;
    };
    const auto absent = [](const std::filesystem::path& path) noexcept
    {
        std::error_code existsError;
        return ! std::filesystem::exists(path, existsError) && ! existsError;
    };
    // Another writer appends to the file: its size and last-write time change.
    const auto append = [](const std::filesystem::path& path, const std::string& bytes) noexcept
    {
        const wil::unique_hfile file(CreateFileW(
            path.c_str(), FILE_APPEND_DATA, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
        DWORD written = 0u;
        return file.is_valid() && WriteFile(file.get(), bytes.data(), static_cast<DWORD>(bytes.size()), &written, nullptr) != FALSE && written == bytes.size();
    };
    const auto addStream = [](const std::filesystem::path& path, std::wstring_view name, std::string_view bytes) noexcept
    {
        const std::wstring streamPath = path.native() + std::wstring(name);
        const wil::unique_hfile stream(CreateFileW(streamPath.c_str(), GENERIC_WRITE, 0u, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr));
        DWORD written = 0u;
        return stream.is_valid() && WriteFile(stream.get(), bytes.data(), static_cast<DWORD>(bytes.size()), &written, nullptr) != FALSE &&
               written == bytes.size();
    };

    bool passed            = true;
    unsigned int caseIndex = 0u;
    for (const Scenario& scenario : kScenarios)
    {
        const bool marker                  = scenario.shape == Shape::CopyWithMarker;
        const bool copy                    = marker || scenario.shape == Shape::CopyPlain || scenario.shape == Shape::CopyWithStream;
        const bool hasStream               = marker || scenario.shape == Shape::FileWithStream || scenario.shape == Shape::CopyWithStream;
        const std::wstring_view streamName = marker ? L":Zone.Identifier" : L":note";
        const std::string_view streamBytes = marker ? "[ZoneTransfer]\r\nZoneId=3\r\n" : "note";
        const bool folder                  = scenario.shape == Shape::FolderEmptied || scenario.shape == Shape::FolderGainsItem;
        const bool unenforced              = scenario.shape == Shape::SharingUnenforced;
        const bool noDestinationIds        = scenario.shape == Shape::ReplaceWithoutIds || scenario.shape == Shape::ReplaceWithoutIdsLong ||
                                             scenario.shape == Shape::PreauthorizedWithoutIds || unenforced;
        const bool replace                 = noDestinationIds || scenario.shape == Shape::ReplaceWithIds;
        const bool sameFile                = scenario.shape == Shape::SameFileTwoNames;
        const bool collides                = replace || sameFile || scenario.shape == Shape::SkipExisting;
        const bool cancelAtCleanup         = scenario.shape == Shape::CancelBoundCleanup || scenario.shape == Shape::CancelByNameCleanup;
        const bool pauseAtCleanup          = cancelAtCleanup || scenario.shape == Shape::FileChanged || scenario.shape == Shape::FolderGainsItem;
        const auto caseRoot                = root / std::format(L"case-{}", caseIndex++);
        auto sourceFolder                  = caseRoot / L"source";
        auto destinationFolder             = caseRoot / L"destination";
        if (scenario.shape == Shape::ReplaceWithoutIdsLong)
        {
            for (unsigned int level = 0u; level < 6u; ++level)
            {
                sourceFolder /= L"source-component-012345678901234567890123456789";
                destinationFolder /= L"destination-component-012345678901234567890123";
            }
        }
        const auto selected      = folder ? sourceFolder / L"album" : sourceFolder / L"harbor.bin";
        const auto sourceFile    = folder ? selected / L"track-01.bin" : selected;
        const auto publishedFile = folder ? destinationFolder / selected.filename() / sourceFile.filename() : destinationFolder / selected.filename();
        const auto addedFile     = selected / L"added.bin";
        if (sameFile)
        {
            // One file in the destination folder; the source folder is a junction to that folder, inside this case's
            // sandbox. The source name and the destination name then reach the same file.
            if (! RecreateEmptyDirectory(caseRoot) || ! RecreateEmptyDirectory(destinationFolder) || ! WriteFileTextFsIo(io, publishedFile, sourceBytes) ||
                ! TryCreateJunction(sourceFolder, destinationFolder))
                return false;
        }
        else if (! RecreateEmptyDirectory(folder ? selected : sourceFolder) || ! RecreateEmptyDirectory(destinationFolder) ||
                 ! WriteFileTextFsIo(io, sourceFile, sourceBytes) || (collides && ! WriteFileTextFsIo(io, publishedFile, occupantBytes)) ||
                 (hasStream && ! addStream(sourceFile, streamName, streamBytes)))
            return false;
        // Except for the exact cleanup case, only the source location lacks IDs, or both lack IDs for a Replace case.
        const auto identityUnsupported = (noDestinationIds ? caseRoot : sourceFolder).native();
        RedSalamander::TestSupport::ScopedEnvironmentVariable identitySupport(
            kSelfTestEnvBindIdentityUnsupportedPath,
            scenario.shape == Shape::CancelBoundCleanup ? std::nullopt : std::optional<std::wstring_view>(identityUnsupported));
        // The probe's control answers as a location that admits a second open of a held file would.
        SetFileOpsSameFileProbeSharingUnenforcedForSelfTest(unenforced);
        const auto restoreSharing = wil::scope_exit([]() noexcept { SetFileOpsSameFileProbeSharingUnenforcedForSelfTest(false); });
        RedSalamander::TestSupport::ScopedEnvironmentVariable openRefused(
            L"REDSALAMANDER_FILEOPS_BIND_OPEN_NOT_SUPPORTED_PATH",
            scenario.shape == Shape::FileOpenFails ? std::optional<std::wstring_view>(selected.native()) : std::nullopt);
        FileOperations::QualifiedEndpoint endpoint{
            .pluginId               = L"builtin/file-system",
            .instanceId             = L"host/default",
            .profileId              = L"local",
            .rootId                 = L"local-test-volume",
            .pathIdentity           = FileSystemPathIdentity::OrdinalIgnoreCaseForLocalFileSystem(),
            .cancellationRouteClass = FileOperations::CancellationRouteClass::Bounded,
        };
        // The Local destination proves what it publishes; the source-side route requires that proof.
        endpoint.verificationHostReadback = true;
        FileOperations::TransferPlan transfer{};
        transfer.intent                         = copy ? FileOperations::TransferIntent::Copy : FileOperations::TransferIntent::Move;
        transfer.strategy                       = copy ? FileOperations::OperationStrategy::Copy : FileOperations::OperationStrategy::Managed;
        transfer.sourceEndpoint                 = endpoint;
        transfer.destinationEndpoint            = endpoint;
        transfer.selectedItems                  = {{.providerPath = selected.native()}};
        transfer.destination.providerFolderPath = destinationFolder.native();
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});
        State::Task task(fileOperations);
        task._operation                     = copy ? FILESYSTEM_COPY : FILESYSTEM_MOVE;
        task._flags                         = scenario.shape == Shape::PreauthorizedWithoutIds ? FILESYSTEM_FLAG_ALLOW_OVERWRITE : FILESYSTEM_FLAG_NONE;
        task._executionMode                 = State::ExecutionMode::PerItem;
        task._fileSystem                    = localFileSystem;
        task._sourcePaths                   = {selected};
        task._sourcePluginId                = endpoint.pluginId;
        task._sourcePluginShortId           = L"file";
        task._sourceInstanceContext         = endpoint.instanceId;
        const std::wstring extendedSelected = Common::Paths::ToExtendedWin32Path(selected.native());
        task._sourcePathAttributesHint      = {GetFileAttributesW(extendedSelected.c_str())};
        task._perItemMaxConcurrency         = 1u;
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationFolder,
                                        .pluginId        = endpoint.pluginId,
                                        .pluginShortId   = L"file",
                                        .instanceContext = endpoint.instanceId});
        task.InitializeSourceItemResultBuilders();
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        // A source whose open fails may already be refused while the task prepares; that is the same refusal.
        const HRESULT prepareHr = task.PrepareMutationInterlockScopes();
        if (FAILED(prepareHr) && scenario.shape != Shape::FileOpenFails && ! sameFile)
            return false;

        // Pause after publication, just before the bridge can remove the original.
        if (pauseAtCleanup)
            SetFileOpsBridgeMoveSourceCleanupPauseForSelfTest(true, 30'000ull);
        // A second thread answers decisions (Replace or Skip for the collision cases, Cancel for any other, which is
        // unexpected) and, at the pause, changes the source or cancels before releasing the bridge.
        const Action wantedAnswer = replace || sameFile ? Action::Overwrite : Action::Skip;
        std::atomic<unsigned int> answered{0u};
        std::atomic<bool> answerOffered{true};
        std::atomic<bool> pauseEntered{false};
        std::atomic<bool> actedAtPause{false};
        HRESULT executeHr = prepareHr;
        if (SUCCEEDED(prepareHr))
        {
            const std::jthread responder([&](const std::stop_token stop) noexcept
            {
                uint64_t answeredGeneration = 0u;
                while (! stop.stop_requested())
                {
                    if (pauseAtCleanup && ! pauseEntered.load(std::memory_order_acquire) && HasFileOpsBridgeMoveSourceCleanupPauseEnteredForSelfTest())
                    {
                        bool acted = false;
                        if (cancelAtCleanup)
                        {
                            task.RequestCancel();
                            acted = true;
                        }
                        else
                        {
                            acted = scenario.shape == Shape::FileChanged ? append(sourceFile, appendedBytes) : WriteFileTextFsIo(io, addedFile, sourceBytes);
                        }
                        actedAtPause.store(acted, std::memory_order_release);
                        pauseEntered.store(true, std::memory_order_release);
                        ReleaseFileOpsBridgeMoveSourceCleanupPauseForSelfTest();
                    }
                    if (const auto prompt = TryGetConflictPromptCopy(&task);
                        prompt.has_value() && prompt->generation != answeredGeneration && ! prompt->metadataLoading && prompt->buttonsPublishable)
                    {
                        const auto offeredEnd = prompt->actions.begin() + static_cast<std::ptrdiff_t>(prompt->actionCount);
                        const bool offered    = std::find(prompt->actions.begin(), offeredEnd, wantedAnswer) != offeredEnd;
                        if (collides && ! offered)
                            answerOffered.store(false, std::memory_order_release);
                        if (task.SubmitConflictDecision(prompt->generation, collides && offered ? wantedAnswer : Action::Cancel, false))
                        {
                            answeredGeneration = prompt->generation;
                            answered.fetch_add(1u, std::memory_order_acq_rel);
                        }
                    }
                    Sleep(2);
                }
            });
            executeHr = task.ExecuteOperation();
        }
        if (pauseAtCleanup)
        {
            ReleaseFileOpsBridgeMoveSourceCleanupPauseForSelfTest();
            SetFileOpsBridgeMoveSourceCleanupPauseForSelfTest(false);
        }
        const HRESULT finalHr = task.FinalizeTypedItemResults(executeHr);
        task._resultHr.store(finalHr, std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);

        const unsigned int prompts = answered.load(std::memory_order_acquire);
        const bool paused          = pauseEntered.load(std::memory_order_acquire) && actedAtPause.load(std::memory_order_acquire);
        bool outcome               = false;
        std::vector<State::TaskDiagnosticEntry> retentionDiagnostics;
        fileOperations.CollectDiagnostics(retentionDiagnostics);
        switch (scenario.shape)
        {
            case Shape::FileUnchanged:
                outcome = prompts == 0u && absent(sourceFile) && holds(publishedFile, sourceBytes) && summary.publishedItemCount == 1u &&
                          summary.removedSourceCount == 1u && summary.retainedSourceCount == 0u && summary.failedItemCount == 0u && SUCCEEDED(finalHr);
                break;
            case Shape::FileChanged:
                outcome = prompts == 0u && paused && holds(sourceFile, sourceBytes + appendedBytes) && holds(publishedFile, sourceBytes) &&
                          summary.publishedItemCount == 1u && summary.removedSourceCount == 0u && summary.retainedSourceCount == 1u &&
                          summary.failedItemCount == 0u;
                break;
            case Shape::CancelBoundCleanup:
            case Shape::CancelByNameCleanup:
            {
                const auto& item = task._sourceItemResultBuilders.front().terminal;
                outcome = prompts == 0u && paused && holds(sourceFile, sourceBytes) && holds(publishedFile, sourceBytes) &&
                          finalHr == HRESULT_FROM_WIN32(ERROR_CANCELLED) && item && item->walkedOutcomes &&
                          item->walkedOutcomes->intentionalSourceRetained == 0u && summary.stoppedByUser && ! summary.quietUserChoice &&
                          summary.publishedItemCount == 1u && summary.retainedSourceCount == 1u && summary.removedSourceCount == 0u &&
                          summary.copiedSourceRetainedWorkItemCount == 1u && summary.completedWorkItemCount == 0u && summary.failedWorkItemCount == 0u &&
                          summary.indeterminateWorkItemCount == 0u && summary.warningCount == 0u && summary.errorCount == 0u &&
                          summary.resultSummary.contains(FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_KEPT, 1ull)) &&
                          ! summary.resultSummary.contains(FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_MOVED, 0ull));
                break;
            }
            case Shape::FileWithStream:
                outcome = prompts == 0u && holds(sourceFile, sourceBytes) && holds(publishedFile, sourceBytes) && summary.publishedItemCount == 1u &&
                          summary.removedSourceCount == 0u && summary.retainedSourceCount == 1u && summary.failedItemCount == 0u;
                break;
            case Shape::CopyPlain:
                outcome = prompts == 0u && finalHr == S_OK && holds(sourceFile, sourceBytes) && holds(publishedFile, sourceBytes) &&
                          task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u && summary.publishedItemCount == 1u &&
                          summary.removedSourceCount == 0u && summary.failedItemCount == 0u;
                break;
            case Shape::CopyWithStream:
            case Shape::CopyWithMarker:
            {
                constexpr HRESULT refused   = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
                const auto& item            = task._sourceItemResultBuilders.front().terminal;
                const bool localizedRefusal = std::ranges::count_if(retentionDiagnostics,
                                                                    [&](const State::TaskDiagnosticEntry& diagnostic) noexcept
                {
                    return diagnostic.taskId == task._taskId && diagnostic.category == L"bridge.metadata.copyByNameRefused" && diagnostic.status == refused &&
                           diagnostic.severity == State::DiagnosticSeverity::Error && diagnostic.userText.messageId == IDS_FILEOPS_DIAG_COPY_METADATA_BY_NAME &&
                           diagnostic.sourcePath == sourceFile.native() && diagnostic.destinationPath == publishedFile.native();
                }) == 1;
                std::error_code inventoryError;
                const bool emptyDestination = std::filesystem::is_empty(MakeExtendedPathForSelfTest(destinationFolder), inventoryError) && ! inventoryError;
                outcome = prompts == 0u && finalHr == refused && localizedRefusal && holds(sourceFile, sourceBytes) &&
                          SelfTest::FileContentsEqual(sourceFile.native() + std::wstring(streamName), streamBytes) && emptyDestination &&
                          task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 0u && summary.publishedItemCount == 0u &&
                          summary.removedSourceCount == 0u && summary.failedItemCount == 1u && item && item->status == refused &&
                          item->completion == FileOperations::ItemCompletion::Failed && item->publication == FileOperations::PublicationState::NotPublished &&
                          item->sourceDisposition == FileOperations::SourceDisposition::Retained;
                break;
            }
            case Shape::FileOpenFails:
                outcome = prompts == 0u && FAILED(executeHr) && executeHr != HRESULT_FROM_WIN32(ERROR_CANCELLED) && holds(sourceFile, sourceBytes) &&
                          absent(publishedFile) && summary.publishedItemCount == 0u && summary.removedSourceCount == 0u;
                break;
            case Shape::FolderEmptied:
                outcome = prompts == 0u && absent(selected) && holds(publishedFile, sourceBytes) && summary.removedSourceCount == 1u &&
                          summary.retainedSourceCount == 0u && summary.failedItemCount == 0u && SUCCEEDED(finalHr);
                break;
            case Shape::FolderGainsItem:
                outcome = prompts == 0u && paused && absent(sourceFile) && holds(addedFile, sourceBytes) && holds(publishedFile, sourceBytes) &&
                          absent(destinationFolder / selected.filename() / addedFile.filename()) && summary.removedSourceCount == 0u &&
                          summary.retainedSourceCount == 1u && summary.failedItemCount == 0u;
                break;
            case Shape::ReplaceWithoutIds:
            case Shape::ReplaceWithoutIdsLong:
            case Shape::PreauthorizedWithoutIds:
            case Shape::ReplaceWithIds:
                outcome = prompts == 1u && answerOffered.load(std::memory_order_acquire) && absent(sourceFile) && holds(publishedFile, sourceBytes) &&
                          summary.publishedItemCount == 1u && summary.removedSourceCount == 1u && summary.failedItemCount == 0u && SUCCEEDED(finalHr);
                break;
            case Shape::SkipExisting:
                // Both files stay as they were: nothing is published and no source is removed.
                outcome = prompts == 1u && answerOffered.load(std::memory_order_acquire) && holds(sourceFile, sourceBytes) &&
                          holds(publishedFile, occupantBytes) && summary.publishedItemCount == 0u && summary.removedSourceCount == 0u &&
                          summary.failedItemCount == 0u;
                break;
            case Shape::SharingUnenforced:
                // The replacement is made; the source stays, because nothing proved it is another file than the one replaced.
                outcome = prompts == 1u && answerOffered.load(std::memory_order_acquire) && holds(sourceFile, sourceBytes) &&
                          holds(publishedFile, sourceBytes) && summary.publishedItemCount == 1u && summary.removedSourceCount == 0u &&
                          summary.retainedSourceCount == 1u && summary.failedItemCount == 0u;
                break;
            case Shape::SameFileTwoNames:
                // The one file is still there under both names with its bytes, whichever way the task ended (a refused
                // replacement or a replacement followed by the same-file answer): no source is ever removed.
                outcome = holds(publishedFile, sourceBytes) && holds(sourceFile, sourceBytes) && summary.removedSourceCount == 0u;
                break;
        }
        const bool retentionReasonsLocalized = std::ranges::all_of(retentionDiagnostics, [&](const State::TaskDiagnosticEntry& entry) noexcept {
            return entry.taskId != task._taskId || entry.category != L"bridge.move.sourceRetained" || entry.userText.messageId != 0u;
        });
        const bool matches                   = outcome && (pauseAtCleanup ? paused : true) && retentionReasonsLocalized;
        AppendLog(std::format(L"Identity-less source {} {}: execute=0x{:08X} final=0x{:08X} prompts={} paused={} published={} removed={} retained={} "
                              L"failed={} passed={}",
                              copy ? L"Copy" : L"Move",
                              scenario.name,
                              static_cast<unsigned long>(executeHr),
                              static_cast<unsigned long>(finalHr),
                              prompts,
                              paused,
                              summary.publishedItemCount,
                              summary.removedSourceCount,
                              summary.retainedSourceCount,
                              summary.failedItemCount,
                              matches));
        passed = matches && passed;
    }
    return passed;
}

// Exercise the real Local Copy executor and typed finalizer for successful empty-directory
// merges. Existing destinations must remain untouched while the empty source is retained;
// the new-destination control proves the fixture reaches the publication path as well.
[[nodiscard]] bool RunFileOperationLocalEmptyDirectoryCopyNoOpSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                       const wil::com_ptr<IFileSystem>& localFileSystem,
                                                                       IInformations* localInfo,
                                                                       const std::filesystem::path& testRoot) noexcept
{
    using Task = FolderWindow::FileOperationState::Task;
    if (! localFileSystem || localInfo == nullptr || testRoot.empty())
        return false;

    std::string originalConfiguration;
    if (! BackupPluginConfiguration(localInfo, originalConfiguration))
    {
        AppendLog(L"Local empty-directory Copy fixture: could not capture the Local provider configuration.");
        return false;
    }
    bool configurationRestored      = false;
    const auto restoreConfiguration = wil::scope_exit([&]() noexcept
    {
        if (! configurationRestored && ! SetPluginConfiguration(localInfo, originalConfiguration))
            AppendLog(L"Local empty-directory Copy fixture: failed to restore the exact Local provider configuration.");
    });

    const uint64_t runToken          = (static_cast<uint64_t>(GetCurrentProcessId()) << 32u) ^ GetTickCount64();
    const std::filesystem::path root = testRoot / std::format(L"local-empty-copy-noop-{:016X}", runToken);
    bool fixtureCleanupVerified      = false;
    const auto removeFixture         = wil::scope_exit([&]() noexcept
    {
        if (fixtureCleanupVerified)
            return;
        const bool removed = SelfTest::RemoveAll(root);
        std::error_code cleanupError;
        const bool rootAbsent = ! std::filesystem::exists(root, cleanupError) && ! cleanupError;
        if (! removed || ! rootAbsent)
            AppendLog(std::format(L"Local empty-directory Copy fixture fallback cleanup failed (removed={}, rootAbsent={}, error={}).",
                                  removed,
                                  rootAbsent,
                                  cleanupError.value()));
    });

    const auto exactlyContains = [](const std::filesystem::path& directory, const std::initializer_list<std::wstring_view> expectedChildren) noexcept
    {
        std::error_code ec;
        // The runner's owned path may already approach MAX_PATH before FindFirst adds its
        // search suffix. Observe it through the same extended-path helper as fixture creation.
        std::filesystem::directory_iterator it(std::filesystem::path(MakeExtendedPathForSelfTest(directory)), ec);
        if (ec)
        {
            AppendLog(std::format(L"Local empty-directory Copy inventory: '{}' could not be opened ({}).", directory.native(), ec.value()));
            return false;
        }
        const std::filesystem::directory_iterator end;
        size_t actualCount = 0u;
        while (it != end)
        {
            const std::wstring name = it->path().filename().native();
            if (std::find(expectedChildren.begin(), expectedChildren.end(), name) == expectedChildren.end())
            {
                AppendLog(std::format(L"Local empty-directory Copy inventory: unexpected '{}' in '{}'.", name, directory.native()));
                return false;
            }
            ++actualCount;
            it.increment(ec);
            if (ec)
                return false;
        }
        if (actualCount != expectedChildren.size())
            AppendLog(std::format(
                L"Local empty-directory Copy inventory: '{}' contains {} items, expected {}.", directory.native(), actualCount, expectedChildren.size()));
        return actualCount == expectedChildren.size();
    };

    uint64_t caseOrdinal = 0u;
    const auto runCase   = [&](const unsigned int concurrency,
                               const std::wstring_view label,
                               const bool sourceHasEmptyChild,
                               const bool existingDestination,
                               const bool destinationHasSentinel,
                               const bool directProvider) noexcept
    {
        const std::string configuration = std::format(R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":{}}})json", concurrency);
        if (! SetPluginConfiguration(localInfo, configuration))
        {
            AppendLog(std::format(L"Local empty-directory Copy {}: could not set concurrency cap {}.", label, concurrency));
            return false;
        }

        const std::filesystem::path caseRoot          = root / std::format(L"{}-{}-cap{}", directProvider ? L"provider" : L"executor", label, concurrency);
        const std::filesystem::path sourceParent      = caseRoot / L"source-parent";
        const std::filesystem::path destinationParent = caseRoot / L"destination-parent";
        const std::filesystem::path source            = sourceParent / L"empty-tree";
        const std::filesystem::path destination       = destinationParent / L"empty-tree";
        const std::filesystem::path sourceChild       = source / L"empty-child";
        const std::filesystem::path destinationChild  = destination / L"empty-child";
        const std::filesystem::path sentinel          = destination / L"sentinel.txt";
        if (! RecreateEmptyDirectory(source) || ! RecreateEmptyDirectory(destinationParent) || (sourceHasEmptyChild && ! RecreateEmptyDirectory(sourceChild)) ||
            (existingDestination && ! RecreateEmptyDirectory(destination)) ||
            (existingDestination && sourceHasEmptyChild && ! RecreateEmptyDirectory(destinationChild)) ||
            (destinationHasSentinel &&
             ! FileOperationItemResultReducerSelfTestInternal::WriteTextFile(localFileSystem.get(), sentinel.native(), "preserve-me")))
        {
            AppendLog(std::format(L"Local empty-directory Copy {}: failed to create private source/destination paths.", label));
            return false;
        }

        FileOperations::QualifiedEndpoint sourceEndpoint{};
        FileOperations::QualifiedEndpoint destinationEndpoint{};
        if (! FileOperations::TryQualifyEndpointForSelfTest(
                localFileSystem, source.native(), FILESYSTEM_COPY, L"builtin/file-system", L"host/default", sourceEndpoint) ||
            ! FileOperations::TryQualifyEndpointForSelfTest(
                localFileSystem, destinationParent.native(), FILESYSTEM_COPY, L"builtin/file-system", L"host/default", destinationEndpoint))
        {
            AppendLog(std::format(L"Local empty-directory Copy {}: Local endpoints did not qualify.", label));
            return false;
        }

        FileOperations::TransferPlan transfer{};
        transfer.intent                         = FileOperations::TransferIntent::Copy;
        transfer.strategy                       = FileOperations::OperationStrategy::Copy;
        transfer.sourceEndpoint                 = std::move(sourceEndpoint);
        transfer.destinationEndpoint            = std::move(destinationEndpoint);
        transfer.selectedItems                  = {{.providerPath = source.native()}};
        transfer.destination.providerFolderPath = destinationParent.native();
        const auto plans                        = std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}});

        auto taskStorage = std::make_unique<Task>(fileOperations);
        Task& task       = *taskStorage;
        task.StorePlans(plans);
        task._operation = FILESYSTEM_COPY;
        task._executionMode =
            directProvider ? FolderWindow::FileOperationState::ExecutionMode::BulkItems : FolderWindow::FileOperationState::ExecutionMode::PerItem;
        task._fileSystem            = localFileSystem;
        task._sourcePaths           = {source};
        task._flags                 = FILESYSTEM_FLAG_RECURSIVE;
        task._taskId                = 0xE000000000000000ull | ((runToken + (++caseOrdinal * 2u) + (directProvider ? 1u : 0u)) & 0x0FFFFFFFFFFFFFFFull);
        task._sourcePluginId        = L"builtin/file-system";
        task._sourcePluginShortId   = L"file";
        task._sourceInstanceContext = L"host/default";
        task.InitializeAdmissionInputs(plans,
                                       {.fileSystem      = localFileSystem,
                                        .folder          = destinationParent,
                                        .pluginId        = L"builtin/file-system",
                                        .pluginShortId   = L"file",
                                        .instanceContext = L"host/default"});
        task._sourcePathAttributesHint = {GetFileAttributesW(source.c_str())};
        task.InitializeSourceItemResultBuilders();
        const auto removeFixtureDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });
        if (task._sourcePathAttributesHint.front() == INVALID_FILE_ATTRIBUTES)
        {
            AppendLog(std::format(L"Local empty-directory Copy {}: source attributes were unavailable before admission.", label));
            return false;
        }

        HRESULT operationHr = E_UNEXPECTED;
        if (directProvider)
        {
            task.MarkSourceItemsMutationPossible();
            FileSystemOptions options{};
            options.sizeBytes              = sizeof(FileSystemOptions);
            options.copyMoveMaxConcurrency = concurrency;
            options.operationControl       = &task;
            options.operationControlCookie = nullptr;
            task._dbgCallbackActiveScopeCount.fetch_add(1u, std::memory_order_relaxed);
            const auto callbackScope = wil::scope_exit([&]() noexcept { task._dbgCallbackActiveScopeCount.fetch_sub(1u, std::memory_order_relaxed); });
            operationHr              = localFileSystem->CopyItem(source.c_str(), destination.c_str(), FILESYSTEM_FLAG_RECURSIVE, &options, &task, nullptr);
        }
        else
        {
            operationHr = task.ExecuteOperation();
        }
        const HRESULT finalHr       = task.FinalizeTypedItemResults(operationHr);
        const bool hasSingleBuilder = task._sourceItemResultBuilders.size() == 1u;
        const auto* builder         = hasSingleBuilder ? std::addressof(task._sourceItemResultBuilders.front()) : nullptr;
        const auto* item            = builder != nullptr && builder->terminal.has_value() ? std::addressof(builder->terminal.value()) : nullptr;
        const auto* receipt         = builder != nullptr && builder->mutation.has_value() ? std::addressof(builder->mutation.value()) : nullptr;
        const bool noop             = existingDestination;
        std::error_code fsError;
        const bool sourceExists = std::filesystem::is_directory(source, fsError) && ! fsError;
        if (fsError)
        {
            AppendLog(std::format(L"Local empty-directory Copy {}: checking the source directory failed ({}).", label, fsError.value()));
            return false;
        }
        const bool destinationExists = std::filesystem::is_directory(destination, fsError) && ! fsError;
        if (fsError)
        {
            AppendLog(std::format(L"Local empty-directory Copy {}: checking the destination directory failed ({}).", label, fsError.value()));
            return false;
        }
        const bool sourceShape =
            sourceExists && (sourceHasEmptyChild ? exactlyContains(source, {L"empty-child"}) && exactlyContains(sourceChild, {}) : exactlyContains(source, {}));
        bool destinationShape = false;
        if (destinationExists)
        {
            if (sourceHasEmptyChild)
            {
                destinationShape =
                    destinationHasSentinel ? exactlyContains(destination, {L"empty-child", L"sentinel.txt"}) : exactlyContains(destination, {L"empty-child"});
                destinationShape = destinationShape && exactlyContains(destinationChild, {});
            }
            else
            {
                destinationShape = destinationHasSentinel ? exactlyContains(destination, {L"sentinel.txt"}) : exactlyContains(destination, {});
            }
        }
        std::string sentinelText;
        wil::com_ptr<IFileSystemIO> localIo;
        const bool sentinelPreserved =
            ! destinationHasSentinel || (SUCCEEDED(localFileSystem->QueryInterface(IID_PPV_ARGS(localIo.addressof()))) && localIo &&
                                         ReadFileTextFsIo(localIo, sentinel.native(), sentinelText) && sentinelText == "preserve-me");
        const unsigned int expectedCallbacks = directProvider ? 1u : 0u;
        const FileOperations::PublicationState expectedPublication =
            noop ? FileOperations::PublicationState::NotPublished : FileOperations::PublicationState::Published;
        const FileOperations::OwnedStageDisposition expectedStage =
            noop ? FileOperations::OwnedStageDisposition::NotCreated : FileOperations::OwnedStageDisposition::Published;
        const bool receiptMatch = directProvider ? receipt != nullptr && receipt->outcomeKnown == TRUE && receipt->mutationCommitted == (noop ? FALSE : TRUE) &&
                                                       receipt->originalStillPresent == TRUE &&
                                                       receipt->ownedStageDisposition ==
                                                           (noop ? FileSystemOwnedStageDisposition::NotCreated : FileSystemOwnedStageDisposition::Published)
                                                 : receipt == nullptr;
        const bool axesMatch    = item != nullptr && item->completion == FileOperations::ItemCompletion::Completed && item->status == S_OK &&
                                  item->publication == expectedPublication && item->sourceDisposition == FileOperations::SourceDisposition::Retained &&
                                  item->ownedStageDisposition == expectedStage && receiptMatch;
        const bool matches      = hasSingleBuilder && operationHr == S_OK && finalHr == S_OK &&
                                  task._itemCompletedCallbackCount.load(std::memory_order_acquire) == expectedCallbacks &&
                                  (directProvider || task._perItemMaxConcurrencyBudget == concurrency) && axesMatch && task._perf.conflictPromptCount == 0u &&
                                  sourceShape && destinationShape && sentinelPreserved;
        if (! matches)
        {
            AppendLog(std::format(L"Local empty-directory Copy {} {} cap{} mismatch: operation=0x{:08X} final=0x{:08X} callbackCount={} budget={} "
                                  L"builders={} status=0x{:08X} completion={} publication={} sourceDisposition={} stage={} prompts={} "
                                  L"source={} destination={} sentinel={} receiptKnown={} committed={} originalPresent={} receiptStage={}",
                                  directProvider ? L"provider" : L"executor",
                                  label,
                                  concurrency,
                                  static_cast<unsigned long>(operationHr),
                                  static_cast<unsigned long>(finalHr),
                                  task._itemCompletedCallbackCount.load(std::memory_order_acquire),
                                  task._perItemMaxConcurrencyBudget,
                                  task._sourceItemResultBuilders.size(),
                                  static_cast<unsigned long>(item ? item->status : E_UNEXPECTED),
                                  item ? static_cast<unsigned>(item->completion) : UINT_MAX,
                                  item ? static_cast<unsigned>(item->publication) : UINT_MAX,
                                  item ? static_cast<unsigned>(item->sourceDisposition) : UINT_MAX,
                                  item ? static_cast<unsigned>(item->ownedStageDisposition) : UINT_MAX,
                                  task._perf.conflictPromptCount,
                                  sourceShape,
                                  destinationShape,
                                  sentinelPreserved,
                                  receipt != nullptr && receipt->outcomeKnown == TRUE,
                                  receipt != nullptr && receipt->mutationCommitted == TRUE,
                                  receipt != nullptr && receipt->originalStillPresent == TRUE,
                                  receipt ? static_cast<unsigned>(receipt->ownedStageDisposition) : UINT_MAX));
        }
        return matches;
    };

    bool casesPassed = true;
    for (const unsigned int concurrency : {1u, 4u})
    {
        for (const bool directProvider : {false, true})
        {
            casesPassed = runCase(concurrency, L"existing-empty", false, true, false, directProvider) && casesPassed;
            casesPassed = runCase(concurrency, L"existing-sentinel", false, true, true, directProvider) && casesPassed;
            casesPassed = runCase(concurrency, L"existing-nested", true, true, false, directProvider) && casesPassed;
            casesPassed = runCase(concurrency, L"existing-nested-sentinel", true, true, true, directProvider) && casesPassed;
            casesPassed = runCase(concurrency, L"new-destination", true, false, false, directProvider) && casesPassed;
        }
    }

    configurationRestored = SetPluginConfiguration(localInfo, originalConfiguration);
    if (! configurationRestored)
        AppendLog(L"Local empty-directory Copy fixture: failed to restore the exact Local provider configuration.");
    const bool removed = SelfTest::RemoveAll(root);
    std::error_code cleanupError;
    const bool rootAbsent  = ! std::filesystem::exists(root, cleanupError) && ! cleanupError;
    fixtureCleanupVerified = rootAbsent;
    if (! removed || ! rootAbsent)
        AppendLog(std::format(
            L"Local empty-directory Copy fixture checked cleanup failed (removed={}, rootAbsent={}, error={}).", removed, rootAbsent, cleanupError.value()));
    return casesPassed && configurationRestored && removed && rootAbsent;
}

[[nodiscard]] bool RunFileOperationItemResultReducerSelfTest() noexcept
{
    using FileOperationItemResultReducer::Classification;
    using FileOperationItemResultReducer::ExecutionPhase;
    using FileOperationItemResultReducer::Input;
    using FileOperationItemResultReducer::ReceiptState;
    using FileOperationItemResultReducer::Reduce;
    using FileOperations::ItemCompletion;
    using FileOperations::OwnedStageDisposition;
    using FileOperations::PublicationState;
    using FileOperations::SourceDisposition;

    const auto expect = [](const Input& input,
                           const PublicationState publication,
                           const SourceDisposition source,
                           const ItemCompletion completion,
                           const HRESULT status,
                           const OwnedStageDisposition stage = OwnedStageDisposition::NotApplicable) noexcept
    {
        const Classification actual = Reduce(input);
        const bool matches          = actual.publication == publication && actual.sourceDisposition == source && actual.completion == completion &&
                                      actual.status == status && actual.ownedStageDisposition == stage;
        if (! matches)
            AppendLog(std::format(L"Receipt matrix mismatch: op={} phase={} receipt={} hr=0x{:08X}; expected pub/source/completion/stage={}/{}/{}/{} "
                                  L"hr=0x{:08X}; actual={}/{}/{}/{} hr=0x{:08X}",
                                  static_cast<unsigned>(input.operation),
                                  static_cast<unsigned>(input.phase),
                                  static_cast<unsigned>(input.receiptState),
                                  static_cast<unsigned long>(input.status),
                                  static_cast<unsigned>(publication),
                                  static_cast<unsigned>(source),
                                  static_cast<unsigned>(completion),
                                  static_cast<unsigned>(stage),
                                  static_cast<unsigned long>(status),
                                  static_cast<unsigned>(actual.publication),
                                  static_cast<unsigned>(actual.sourceDisposition),
                                  static_cast<unsigned>(actual.completion),
                                  static_cast<unsigned>(actual.ownedStageDisposition),
                                  static_cast<unsigned long>(actual.status)));
        return matches;
    };
    const auto operationFamily = [&](const FileSystemOperation operation) noexcept
    {
        Input input{};
        input.operation             = operation;
        input.phase                 = ExecutionPhase::Preparing;
        input.receiptState          = ReceiptState::Missing;
        input.status                = HRESULT_FROM_WIN32(ERROR_CANCELLED);
        input.cancellationRequested = true;
        if (! expect(input, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Canceled, HRESULT_FROM_WIN32(ERROR_CANCELLED)))
            return false;
        // Before the gate the status alone decides completion, even under a requested cancel: a
        // root's own setup failure stays Failed, never Unknown. The dense finalizer supplies the
        // cancellation status to a root stopped before dispatch so a sibling's failure is not its own.
        input.status = HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
        if (! expect(input, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Failed, HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED)))
            return false;
        input.status = HRESULT_FROM_WIN32(ERROR_CANCELLED);

        input.receiptState          = ReceiptState::Malformed;
        input.ownedStageDisposition = OwnedStageDisposition::Unknown;
        if (! expect(input, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Canceled, HRESULT_FROM_WIN32(ERROR_CANCELLED)))
            return false;
        input.receiptState          = ReceiptState::ExplicitUnknown;
        input.ownedStageDisposition = OwnedStageDisposition::NotApplicable;
        if (! expect(input,
                     operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::Unknown,
                     operation == FILESYSTEM_COPY ? SourceDisposition::Retained : SourceDisposition::Unknown,
                     ItemCompletion::Indeterminate,
                     HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)))
            return false;
        input.receiptState = ReceiptState::Missing;

        input.phase  = ExecutionPhase::MutationPossible;
        input.status = S_OK;
        if (operation == FILESYSTEM_COPY)
        {
            if (! expect(input, PublicationState::Unknown, SourceDisposition::Retained, ItemCompletion::Indeterminate, HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)))
                return false;
        }
        else if (operation == FILESYSTEM_DELETE)
        {
            if (! expect(
                    input, PublicationState::NotAttempted, SourceDisposition::Unknown, ItemCompletion::Indeterminate, HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)))
                return false;
        }
        else if (! expect(input, PublicationState::Unknown, SourceDisposition::Unknown, ItemCompletion::Indeterminate, HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)))
        {
            return false;
        }

        input.cancellationRequested = false;
        input.status                = HRESULT_FROM_WIN32(ERROR_OPERATION_ABORTED);
        if (! expect(input,
                     operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::Unknown,
                     operation == FILESYSTEM_COPY ? SourceDisposition::Retained : SourceDisposition::Unknown,
                     ItemCompletion::Failed,
                     HRESULT_FROM_WIN32(ERROR_OPERATION_ABORTED)))
            return false;

        return true;
    };

    if (! operationFamily(FILESYSTEM_COPY) || ! operationFamily(FILESYSTEM_MOVE) || ! operationFamily(FILESYSTEM_DELETE))
        return false;

    // Neither S_FALSE nor a Skip on another child proves what happened in this attempt.
    Input rawStatus{};
    rawStatus.operation = FILESYSTEM_MOVE;
    rawStatus.phase     = ExecutionPhase::MutationPossible;
    rawStatus.status    = S_FALSE;
    if (! expect(rawStatus, PublicationState::Unknown, SourceDisposition::Unknown, ItemCompletion::Indeterminate, HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)))
        return false;
    rawStatus.status                = HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION);
    rawStatus.receiptState          = ReceiptState::Known;
    rawStatus.partiallySkipped      = true;
    rawStatus.cancellationRequested = true;
    if (! expect(rawStatus, PublicationState::NotPublished, SourceDisposition::Retained, ItemCompletion::Failed, rawStatus.status))
        return false;

    // A folder's work counts cannot overwrite its recovery facts. An unwalked atomic folder
    // rename contributes only the unit the provider reported.
    FileOperations::FileOperationItemResult folder{};
    folder.completion        = ItemCompletion::Completed;
    folder.publication       = PublicationState::Published;
    folder.sourceDisposition = SourceDisposition::Removed;
    if (FileOperationItemResultReducer::ObserveWork(FILESYSTEM_MOVE, folder).completed != 1u)
        return false;
    folder.completion        = ItemCompletion::Failed;
    folder.sourceDisposition = SourceDisposition::Retained;
    folder.walkedOutcomes    = FileOperations::FileOperationWorkOutcomes{.completed = 8u, .skipped = 1u, .failed = 1u};
    const auto mixedWork     = FileOperationItemResultReducer::ObserveWork(FILESYSTEM_MOVE, folder);
    if (mixedWork.completed != 8u || mixedWork.skipped != 1u || mixedWork.failed != 1u || mixedWork.indeterminate != 0u)
        return false;

    Input knownSkipStatus{};
    knownSkipStatus.operation            = FILESYSTEM_COPY;
    knownSkipStatus.phase                = ExecutionPhase::MutationPossible;
    knownSkipStatus.receiptState         = ReceiptState::Known;
    knownSkipStatus.status               = S_FALSE;
    knownSkipStatus.mutationCommitted    = true;
    knownSkipStatus.originalStillPresent = true;
    knownSkipStatus.userSkipped          = false;
    if (! expect(knownSkipStatus, PublicationState::Published, SourceDisposition::Retained, ItemCompletion::Completed, S_FALSE))
        return false;
    knownSkipStatus.mutationCommitted = false;
    if (! expect(knownSkipStatus, PublicationState::NotPublished, SourceDisposition::Retained, ItemCompletion::Failed, E_UNEXPECTED))
        return false;

    // Delete must remove the selected root to complete, even when a provider reports
    // a committed mutation. Exercise failure, cancel, Skip and later task-cancel controls
    // independently from the retained storage fact.
    Input retainedDelete{};
    retainedDelete.operation            = FILESYSTEM_DELETE;
    retainedDelete.phase                = ExecutionPhase::MutationPossible;
    retainedDelete.receiptState         = ReceiptState::Known;
    retainedDelete.mutationCommitted    = true;
    retainedDelete.originalStillPresent = true;
    for (const bool laterCancel : {false, true})
    {
        retainedDelete.cancellationRequested = laterCancel;
        for (const HRESULT successfulStatus : {S_OK, S_FALSE})
        {
            retainedDelete.status = successfulStatus;
            if (! expect(retainedDelete, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Failed, E_UNEXPECTED))
                return false;
        }
        for (const HRESULT partialFailure : {E_FAIL, HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)})
        {
            retainedDelete.status = partialFailure;
            if (! expect(retainedDelete, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Failed, partialFailure))
                return false;
        }
        for (const HRESULT cancellation : {E_ABORT, HRESULT_FROM_WIN32(ERROR_CANCELLED)})
        {
            retainedDelete.status = cancellation;
            if (! expect(
                    retainedDelete, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Canceled, HRESULT_FROM_WIN32(ERROR_CANCELLED)))
                return false;
        }
        retainedDelete.status      = S_OK;
        retainedDelete.userSkipped = true;
        if (! expect(retainedDelete, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Skipped, S_FALSE))
            return false;
        retainedDelete.userSkipped          = false;
        retainedDelete.originalStillPresent = false;
        if (! expect(retainedDelete, PublicationState::NotAttempted, SourceDisposition::Removed, ItemCompletion::Completed, S_OK))
            return false;
        retainedDelete.originalStillPresent = true;
    }

    Input emptyDirectoryMerge{};
    emptyDirectoryMerge.operation            = FILESYSTEM_COPY;
    emptyDirectoryMerge.phase                = ExecutionPhase::MutationPossible;
    emptyDirectoryMerge.receiptState         = ReceiptState::Known;
    emptyDirectoryMerge.status               = S_OK;
    emptyDirectoryMerge.mutationCommitted    = false;
    emptyDirectoryMerge.originalStillPresent = true;
    for (const OwnedStageDisposition cleanStage : {OwnedStageDisposition::NotApplicable, OwnedStageDisposition::NotCreated, OwnedStageDisposition::Removed})
    {
        emptyDirectoryMerge.ownedStageDisposition = cleanStage;
        if (! expect(emptyDirectoryMerge, PublicationState::NotPublished, SourceDisposition::Retained, ItemCompletion::Completed, S_OK, cleanStage))
            return false;
    }
    // An ordinary S_FALSE without explicit Skip evidence stays invalid; a surviving or
    // uncertain private stage also prevents the successful no-op interpretation.
    emptyDirectoryMerge.status                = S_FALSE;
    emptyDirectoryMerge.ownedStageDisposition = OwnedStageDisposition::NotCreated;
    if (! expect(emptyDirectoryMerge,
                 PublicationState::NotPublished,
                 SourceDisposition::Retained,
                 ItemCompletion::Failed,
                 E_UNEXPECTED,
                 OwnedStageDisposition::NotCreated))
        return false;
    emptyDirectoryMerge.status = S_OK;
    for (const OwnedStageDisposition debtStage : {OwnedStageDisposition::Retained, OwnedStageDisposition::Unknown, OwnedStageDisposition::RetainedIncomplete})
    {
        emptyDirectoryMerge.ownedStageDisposition = debtStage;
        if (! expect(emptyDirectoryMerge,
                     PublicationState::NotPublished,
                     SourceDisposition::Retained,
                     debtStage == OwnedStageDisposition::Retained ? ItemCompletion::Failed : ItemCompletion::Indeterminate,
                     debtStage == OwnedStageDisposition::Retained ? E_UNEXPECTED : HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE),
                     debtStage))
            return false;
    }
    emptyDirectoryMerge.ownedStageDisposition = OwnedStageDisposition::NotCreated;
    emptyDirectoryMerge.userSkipped           = true;
    if (! expect(emptyDirectoryMerge,
                 PublicationState::NotPublished,
                 SourceDisposition::Retained,
                 ItemCompletion::Skipped,
                 S_FALSE,
                 OwnedStageDisposition::NotCreated))
        return false;
    emptyDirectoryMerge.userSkipped           = false;
    emptyDirectoryMerge.status                = HRESULT_FROM_WIN32(ERROR_CANCELLED);
    emptyDirectoryMerge.cancellationRequested = true;
    if (! expect(emptyDirectoryMerge,
                 PublicationState::NotPublished,
                 SourceDisposition::Retained,
                 ItemCompletion::Canceled,
                 HRESULT_FROM_WIN32(ERROR_CANCELLED),
                 OwnedStageDisposition::NotCreated))
        return false;
    // A later task cancel cannot rewrite a completed known no-op receipt.
    emptyDirectoryMerge.status = S_OK;
    if (! expect(emptyDirectoryMerge,
                 PublicationState::NotPublished,
                 SourceDisposition::Retained,
                 ItemCompletion::Completed,
                 S_OK,
                 OwnedStageDisposition::NotCreated))
        return false;
    emptyDirectoryMerge.cancellationRequested = false;
    for (const FileSystemOperation destructiveOperation : {FILESYSTEM_MOVE, FILESYSTEM_DELETE})
    {
        emptyDirectoryMerge.operation = destructiveOperation;
        if (! expect(emptyDirectoryMerge,
                     destructiveOperation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::NotPublished,
                     SourceDisposition::Retained,
                     ItemCompletion::Failed,
                     E_UNEXPECTED,
                     OwnedStageDisposition::NotCreated))
            return false;
    }

    // This exact adapter entry point is used by storeQualifiedItemResult. Its explicit Skip
    // booleans classify the terminal decision while preserving a known commit or non-commit.
    // Cover both the direct and partial-child Skip signals, and ensure an explicit unknown receipt
    // still outranks that decision.
    knownSkipStatus.mutationCommitted          = true;
    const Classification committedExplicitSkip = FileOperationItemResultReducer::ReduceProviderReceipt(knownSkipStatus, true, false);
    const Classification committedPartialSkip  = FileOperationItemResultReducer::ReduceProviderReceipt(knownSkipStatus, false, true);
    if (committedExplicitSkip.completion != ItemCompletion::Skipped || committedExplicitSkip.publication != PublicationState::Published ||
        committedExplicitSkip.sourceDisposition != SourceDisposition::Retained || committedExplicitSkip.status != S_FALSE ||
        committedPartialSkip.completion != ItemCompletion::Skipped || committedPartialSkip.publication != PublicationState::Published ||
        committedPartialSkip.sourceDisposition != SourceDisposition::Retained || committedPartialSkip.status != S_FALSE)
        return false;

    knownSkipStatus.mutationCommitted            = false;
    const Classification uncommittedExplicitSkip = FileOperationItemResultReducer::ReduceProviderReceipt(knownSkipStatus, true, false);
    const Classification uncommittedPartialSkip  = FileOperationItemResultReducer::ReduceProviderReceipt(knownSkipStatus, false, true);
    if (uncommittedExplicitSkip.completion != ItemCompletion::Skipped || uncommittedExplicitSkip.publication != PublicationState::NotPublished ||
        uncommittedExplicitSkip.sourceDisposition != SourceDisposition::Retained || uncommittedExplicitSkip.status != S_FALSE ||
        uncommittedPartialSkip.completion != ItemCompletion::Skipped || uncommittedPartialSkip.publication != PublicationState::NotPublished ||
        uncommittedPartialSkip.sourceDisposition != SourceDisposition::Retained || uncommittedPartialSkip.status != S_FALSE)
        return false;

    knownSkipStatus.receiptState                = ReceiptState::ExplicitUnknown;
    const Classification unknownReceiptWithSkip = FileOperationItemResultReducer::ReduceProviderReceipt(knownSkipStatus, true, false);
    if (unknownReceiptWithSkip.completion != ItemCompletion::Indeterminate || unknownReceiptWithSkip.publication != PublicationState::Unknown ||
        unknownReceiptWithSkip.sourceDisposition != SourceDisposition::Retained || unknownReceiptWithSkip.status != HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE))
        return false;

    // I30 x-datasafety#5: the executor's own status decides a consumed descendant Skip. Exact
    // success after a child Skip is partial work even though a Copy-only or source-kept Move later
    // reports it as S_FALSE; an executor S_FALSE is a whole-root Skip and PARTIAL_COPY already marks
    // the partial merge. Without an observed Skip nothing is promoted.
    if (! FileOperationItemResultReducer::ConsumedDescendantSkip(S_OK, true) || FileOperationItemResultReducer::ConsumedDescendantSkip(S_FALSE, true) ||
        FileOperationItemResultReducer::ConsumedDescendantSkip(HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY), true) ||
        FileOperationItemResultReducer::ConsumedDescendantSkip(S_OK, false) || FileOperationItemResultReducer::ConsumedDescendantSkip(E_FAIL, true))
        return false;

    // The qualified executor uses this exact adapter after a provider returns
    // ERROR_PARTIAL_COPY with an explicit descendant Skip and no mutation receipt.
    // Skip remains terminal, but cannot establish which storage changes committed.
    for (const FileSystemOperation operation : {FILESYSTEM_COPY, FILESYSTEM_MOVE, FILESYSTEM_DELETE})
    {
        for (const bool laterCancellation : {false, true})
        {
            Input partialSkip{};
            partialSkip.operation             = operation;
            partialSkip.phase                 = ExecutionPhase::MutationPossible;
            partialSkip.receiptState          = ReceiptState::Missing;
            partialSkip.status                = HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY);
            partialSkip.cancellationRequested = laterCancellation;
            const auto reduction              = FileOperationItemResultReducer::ReduceProviderReceipt(partialSkip, false, true);
            if (reduction.completion != ItemCompletion::Skipped || reduction.status != S_FALSE ||
                reduction.publication != (operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::Unknown) ||
                reduction.sourceDisposition != (operation == FILESYSTEM_COPY ? SourceDisposition::Retained : SourceDisposition::Unknown))
                return false;
            for (const ReceiptState receipt : {ReceiptState::ExplicitUnknown, ReceiptState::Malformed})
            {
                partialSkip.receiptState = receipt;
                const auto unknown       = FileOperationItemResultReducer::ReduceProviderReceipt(partialSkip, false, true);
                if (unknown.completion != ItemCompletion::Indeterminate || unknown.status != HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE))
                    return false;
            }
        }
    }

    const HRESULT canceled   = HRESULT_FROM_WIN32(ERROR_CANCELLED);
    const HRESULT incomplete = HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE);
    // Structurally valid receipts can still violate the shared mutation contract. Neither Skip
    // nor cancellation (including a later task cancel) can turn their missing truth into Retained.
    for (const FileSystemOperation operation : {FILESYSTEM_COPY, FILESYSTEM_MOVE, FILESYSTEM_DELETE})
    {
        for (const bool sourceAbsent : {false, true})
        {
            for (const HRESULT status : {S_OK, S_FALSE, E_FAIL, canceled})
            {
                for (const bool laterCancel : {false, true})
                {
                    for (const unsigned skipFlags : {0u, 1u, 2u})
                    {
                        Input contradiction{};
                        contradiction.operation             = operation;
                        contradiction.phase                 = ExecutionPhase::MutationPossible;
                        contradiction.receiptState          = ReceiptState::Known;
                        contradiction.status                = status;
                        contradiction.originalStillPresent  = ! sourceAbsent;
                        contradiction.ownedStageDisposition = sourceAbsent ? OwnedStageDisposition::NotApplicable : OwnedStageDisposition::Published;
                        contradiction.cancellationRequested = laterCancel;
                        contradiction.userSkipped           = skipFlags == 1u;
                        contradiction.partiallySkipped      = skipFlags == 2u;
                        if (! expect(contradiction,
                                     operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::Unknown,
                                     operation == FILESYSTEM_COPY ? SourceDisposition::Retained : SourceDisposition::Unknown,
                                     ItemCompletion::Indeterminate,
                                     incomplete,
                                     OwnedStageDisposition::Unknown))
                            return false;

                        contradiction.phase = ExecutionPhase::Preparing;
                        // An earlier decision cannot hide a separate setup failure or a cancellation.
                        // A refusal the user resolved by skipping has its own terminal S_FALSE.
                        const bool skipped = skipFlags != 0u && (status == S_OK || status == S_FALSE);
                        if (! expect(contradiction,
                                     PublicationState::NotAttempted,
                                     SourceDisposition::Retained,
                                     skipped              ? ItemCompletion::Skipped
                                     : status == canceled ? ItemCompletion::Canceled
                                                          : ItemCompletion::Failed,
                                     skipped              ? S_FALSE
                                     : status == canceled ? canceled
                                     : SUCCEEDED(status)  ? E_UNEXPECTED
                                                          : status))
                            return false;
                    }
                }
            }
        }
    }
    for (const ReceiptState receipt : {ReceiptState::ExplicitUnknown, ReceiptState::Malformed})
    {
        Input input{};
        input.operation             = FILESYSTEM_MOVE;
        input.phase                 = ExecutionPhase::MutationPossible;
        input.receiptState          = receipt;
        input.status                = canceled;
        input.cancellationRequested = true;
        input.ownedStageDisposition = receipt == ReceiptState::Malformed ? OwnedStageDisposition::Unknown : OwnedStageDisposition::NotApplicable;
        if (! expect(input, PublicationState::Unknown, SourceDisposition::Unknown, ItemCompletion::Indeterminate, incomplete, input.ownedStageDisposition))
            return false;
    }

    Input lateTaskCancel{};
    lateTaskCancel.operation             = FILESYSTEM_DELETE;
    lateTaskCancel.phase                 = ExecutionPhase::MutationPossible;
    lateTaskCancel.receiptState          = ReceiptState::Missing;
    lateTaskCancel.status                = S_FALSE;
    lateTaskCancel.cancellationRequested = true;
    lateTaskCancel.userSkipped           = true;
    if (! expect(lateTaskCancel, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Skipped, S_FALSE))
        return false;

    // A known committed mutation preserves exact storage truth while cancellation remains the
    // terminal cause. Delete has no publication axis; its source receipt carries the commit.
    for (const FileSystemOperation operation : {FILESYSTEM_COPY, FILESYSTEM_MOVE, FILESYSTEM_DELETE})
    {
        Input input{};
        input.operation             = operation;
        input.phase                 = ExecutionPhase::MutationPossible;
        input.receiptState          = ReceiptState::Known;
        input.status                = canceled;
        input.cancellationRequested = true;
        input.mutationCommitted     = true;
        input.originalStillPresent  = false;
        if (! expect(input,
                     operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::Published,
                     SourceDisposition::Removed,
                     ItemCompletion::Canceled,
                     canceled))
            return false;

        input.originalStillPresent = true;
        if (! expect(input,
                     operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::Published,
                     SourceDisposition::Retained,
                     ItemCompletion::Canceled,
                     canceled))
            return false;

        input.mutationCommitted = false;
        if (! expect(input,
                     operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::NotPublished,
                     SourceDisposition::Retained,
                     ItemCompletion::Canceled,
                     canceled))
            return false;
    }

    // A valid known non-commit with a provider-owned stage that may remain is still indeterminate;
    // publication truth and cleanup truth are independent.
    Input cleanupDebt{};
    cleanupDebt.operation             = FILESYSTEM_COPY;
    cleanupDebt.phase                 = ExecutionPhase::MutationPossible;
    cleanupDebt.receiptState          = ReceiptState::Known;
    cleanupDebt.status                = HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    cleanupDebt.ownedStageDisposition = OwnedStageDisposition::RetainedIncomplete;
    if (! expect(cleanupDebt,
                 PublicationState::NotPublished,
                 SourceDisposition::Retained,
                 ItemCompletion::Indeterminate,
                 incomplete,
                 OwnedStageDisposition::RetainedIncomplete))
        return false;

    // Missing-root receipts are reduced independently: a previous committed Copy cannot leak
    // into a later selected root whose terminal callback is absent at cancellation.
    Input earlierReceipt{};
    earlierReceipt.operation            = FILESYSTEM_COPY;
    earlierReceipt.phase                = ExecutionPhase::MutationPossible;
    earlierReceipt.receiptState         = ReceiptState::Known;
    earlierReceipt.status               = S_OK;
    earlierReceipt.mutationCommitted    = true;
    earlierReceipt.originalStillPresent = true;
    if (! expect(earlierReceipt, PublicationState::Published, SourceDisposition::Retained, ItemCompletion::Completed, S_OK))
        return false;
    earlierReceipt.receiptState          = ReceiptState::Missing;
    earlierReceipt.status                = canceled;
    earlierReceipt.cancellationRequested = true;
    earlierReceipt.mutationCommitted     = false;
    earlierReceipt.originalStillPresent  = true;
    if (! expect(earlierReceipt, PublicationState::Unknown, SourceDisposition::Retained, ItemCompletion::Canceled, canceled))
        return false;

    // Mixed task roots retain independent terminal truth instead of collapsing cancellation or
    // unknown publication from one item into another item's receipt.
    std::array<Classification, 3> mixed{};
    Input mixedInput{};
    mixedInput.operation             = FILESYSTEM_COPY;
    mixedInput.phase                 = ExecutionPhase::MutationPossible;
    mixedInput.receiptState          = ReceiptState::Known;
    mixedInput.status                = S_OK;
    mixedInput.mutationCommitted     = true;
    mixedInput.originalStillPresent  = true;
    mixed[0]                         = Reduce(mixedInput);
    mixedInput.operation             = FILESYSTEM_MOVE;
    mixedInput.receiptState          = ReceiptState::Missing;
    mixedInput.status                = canceled;
    mixedInput.cancellationRequested = true;
    mixedInput.mutationCommitted     = false;
    mixed[1]                         = Reduce(mixedInput);
    mixedInput.operation             = FILESYSTEM_DELETE;
    mixedInput.receiptState          = ReceiptState::ExplicitUnknown;
    mixedInput.cancellationRequested = false;
    mixed[2]                         = Reduce(mixedInput);
    return mixed[0].completion == ItemCompletion::Completed && mixed[0].publication == PublicationState::Published &&
           mixed[1].completion == ItemCompletion::Canceled && mixed[1].publication == PublicationState::Unknown &&
           mixed[1].sourceDisposition == SourceDisposition::Unknown && mixed[2].completion == ItemCompletion::Indeterminate &&
           mixed[2].publication == PublicationState::NotAttempted && mixed[2].sourceDisposition == SourceDisposition::Unknown && mixed[2].status == incomplete;
}

// Exercises the production callback receipt replacement and task-level dense finalizer through
// BulkItems Tasks. The provider callback is driven synchronously so the test needs no UI, worker,
// filesystem mutation, or timing assumption.
// I35 S4 round 3: a receipt that proved part of an item committed stays committed for that item: a later call for
// the same item that reports nothing deleted (a refused retry) never turns it back into "nothing changed".
[[nodiscard]] bool RunFileOperationStickyCommittedReceiptSelfTest(FolderWindow::FileOperationState& fileOperations) noexcept
{
    using Task              = FolderWindow::FileOperationState::Task;
    const uint64_t runToken = (static_cast<uint64_t>(GetCurrentProcessId()) << 32u) ^ GetTickCount64();
    auto taskStorage        = std::make_unique<Task>(fileOperations);
    Task& task              = *taskStorage;
    task._operation         = FILESYSTEM_DELETE;
    task._executionMode     = FolderWindow::FileOperationState::ExecutionMode::PerItem;
    task._sourcePaths       = {std::filesystem::path(L"C:\\sticky-committed-receipt\\folder")};
    task._taskId            = 0xF100000000000000ull | (runToken & 0x00FFFFFFFFFFFFFFull);
    task.InitializeSourceItemResultBuilders();
    const auto removeFixtureDiagnostics = wil::scope_exit([&]() noexcept { fileOperations.DebugRemoveDiagnosticsForTask(task._taskId); });

    Task::PerItemCallbackCookie cookie{0u};
    const FileSystemItemMutationResult partial{sizeof(FileSystemItemMutationResult), TRUE, TRUE, TRUE};
    const FileSystemItemMutationResult refused{sizeof(FileSystemItemMutationResult), TRUE, FALSE, TRUE};
    {
        task._dbgCallbackActiveScopeCount.fetch_add(1u, std::memory_order_relaxed);
        const auto callbackScope = wil::scope_exit([&]() noexcept { task._dbgCallbackActiveScopeCount.fetch_sub(1u, std::memory_order_relaxed); });
        static_cast<void>(task.FileSystemItemCompleted(
            FILESYSTEM_DELETE, 0u, task._sourcePaths.front().c_str(), nullptr, HRESULT_FROM_WIN32(ERROR_DIR_NOT_EMPTY), &partial, nullptr, &cookie));
        static_cast<void>(task.FileSystemItemCompleted(
            FILESYSTEM_DELETE, 0u, task._sourcePaths.front().c_str(), nullptr, HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH), &refused, nullptr, &cookie));
    }
    const std::optional<FileSystemItemMutationResult>& receipt = task._sourceItemResultBuilders.front().mutation;
    const bool sticky = receipt.has_value() && receipt->outcomeKnown == TRUE && receipt->mutationCommitted == TRUE && receipt->originalStillPresent == TRUE;
    if (! sticky)
        AppendLog(std::format(L"Sticky committed receipt: a refused second call left known={} committed={} present={}.",
                              receipt.has_value() ? static_cast<int>(receipt->outcomeKnown) : -1,
                              receipt.has_value() ? static_cast<int>(receipt->mutationCommitted) : -1,
                              receipt.has_value() ? static_cast<int>(receipt->originalStillPresent) : -1));
    return sticky;
}

[[nodiscard]] bool RunFileOperationCanceledMissingReceiptTaskSelfTest(FolderWindow::FileOperationState& fileOperations) noexcept
{
    using Task     = FolderWindow::FileOperationState::Task;
    const auto run = [&](const FileSystemOperation operation, const bool sendCommittedThenNull, const bool omitTerminalCallback) noexcept
    {
        auto taskStorage    = std::make_unique<Task>(fileOperations);
        Task& task          = *taskStorage;
        task._operation     = operation;
        task._executionMode = FolderWindow::FileOperationState::ExecutionMode::BulkItems;
        task._sourcePaths   = {std::filesystem::path(operation == FILESYSTEM_MOVE ? L"C:\\fileops-reducer-move.bin" : L"C:\\fileops-reducer-delete.bin")};

        FileOperations::FileOperationPlan plan;
        if (operation == FILESYSTEM_MOVE)
        {
            FileOperations::TransferPlan transfer{};
            transfer.intent                         = FileOperations::TransferIntent::Move;
            transfer.strategy                       = FileOperations::OperationStrategy::Native;
            transfer.selectedItems                  = {{.providerPath = L"/fileops-reducer/source.bin"}};
            transfer.destination.providerFolderPath = L"/fileops-reducer/destination";
            plan                                    = FileOperations::FileOperationPlan{std::move(transfer)};
        }
        else
        {
            FileOperations::DeletePlan deletion{};
            deletion.selectedItems = {{.providerPath = L"/fileops-reducer/delete.bin"}};
            plan                   = FileOperations::FileOperationPlan{std::move(deletion)};
        }
        task.StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(FileOperations::FileOperationPlanGroup{std::move(plan)}));
        task.InitializeSourceItemResultBuilders();
        task.MarkSourceItemsMutationPossible();

        HRESULT priorHr            = S_OK;
        HRESULT canceledCallbackHr = S_OK;
        bool priorReceiptObserved  = false;
        if (sendCommittedThenNull || ! omitTerminalCallback)
        {
            task._dbgCallbackActiveScopeCount.fetch_add(1u, std::memory_order_relaxed);
            if (sendCommittedThenNull)
            {
                const FileSystemItemMutationResult committed{
                    sizeof(FileSystemItemMutationResult), TRUE, TRUE, FALSE, FileSystemOwnedStageDisposition::Published};
                priorHr              = task.FileSystemItemCompleted(operation, 0u, nullptr, nullptr, S_OK, &committed, nullptr, nullptr);
                priorReceiptObserved = task._sourceItemResultBuilders.front().mutation.has_value();
            }
            task.RequestCancel();
            if (! omitTerminalCallback)
            {
                canceledCallbackHr =
                    task.FileSystemItemCompleted(operation, 0u, nullptr, nullptr, HRESULT_FROM_WIN32(ERROR_CANCELLED), nullptr, nullptr, nullptr);
            }
            task._dbgCallbackActiveScopeCount.fetch_sub(1u, std::memory_order_relaxed);
        }
        else
        {
            task.RequestCancel();
        }

        // Task::Run translates a successful provider return after a durable Cancel
        // before finalization. With a delivered callback its own result still wins.
        const HRESULT executionStatus = omitTerminalCallback ? HRESULT_FROM_WIN32(ERROR_CANCELLED) : S_OK;
        const HRESULT finalHr         = task.FinalizeTypedItemResults(executionStatus);
        const FileOperations::FileOperationItemResult* item =
            task._sourceItemResultBuilders.size() == 1u && task._sourceItemResultBuilders.front().terminal.has_value()
                ? std::addressof(task._sourceItemResultBuilders.front().terminal.value())
                : nullptr;
        const FileSystemRouteContract::MutationClassification recovery =
            FileSystemRouteContract::ClassifyFailedMutation(true, HRESULT_FROM_WIN32(ERROR_CANCELLED), nullptr);
        const bool expectedAxes =
            item != nullptr && item->completion == FileOperations::ItemCompletion::Canceled && item->status == HRESULT_FROM_WIN32(ERROR_CANCELLED) &&
            (operation == FILESYSTEM_MOVE
                 ? item->publication == FileOperations::PublicationState::Unknown && item->sourceDisposition == FileOperations::SourceDisposition::Unknown
                 : item->publication == FileOperations::PublicationState::NotAttempted &&
                       item->sourceDisposition == FileOperations::SourceDisposition::Unknown);
        const bool passed =
            (! sendCommittedThenNull || (priorHr == S_OK && priorReceiptObserved && ! task._sourceItemResultBuilders.front().mutation.has_value())) &&
            (omitTerminalCallback || canceledCallbackHr == HRESULT_FROM_WIN32(ERROR_CANCELLED)) && finalHr == HRESULT_FROM_WIN32(ERROR_CANCELLED) &&
            expectedAxes && recovery == FileSystemRouteContract::MutationClassification::Indeterminate;
        if (! passed)
            AppendLog(std::format(L"Canceled receipt task mismatch: op={} earlierCommit={} omittedCallback={} acknowledgement=0x{:08X} "
                                  L"execution=0x{:08X} aggregate=0x{:08X} expectedAxes={}.",
                                  static_cast<unsigned>(operation),
                                  sendCommittedThenNull,
                                  omitTerminalCallback,
                                  static_cast<unsigned long>(canceledCallbackHr),
                                  static_cast<unsigned long>(executionStatus),
                                  static_cast<unsigned long>(finalHr),
                                  expectedAxes));
        return passed;
    };

    for (const FileSystemOperation operation : {FILESYSTEM_MOVE, FILESYSTEM_DELETE})
    {
        if (! run(operation, true, false) || ! run(operation, false, false) || ! run(operation, false, true))
            return false;
    }
    return true;
}

// Exercise per-root Skip and contradictory statuses/storage receipts through the actual
// callback and dense aggregate reducer, rather than validating only the pure classifier.
[[nodiscard]] bool RunFileOperationReceiptStatusTaskSelfTest(FolderWindow::FileOperationState& fileOperations) noexcept
{
    using Task       = FolderWindow::FileOperationState::Task;
    using Completion = FileOperations::ItemCompletion;
    struct CopyReceiptCase final
    {
        bool committed;
        bool explicitSkip;
        HRESULT callbackStatus;
        HRESULT expectedItemStatus;
        HRESULT expectedAggregate;
        Completion expectedCompletion;
    };
    constexpr std::array copyCases{
        CopyReceiptCase{false, false, S_OK, S_OK, S_OK, Completion::Completed},
        CopyReceiptCase{false, false, S_FALSE, E_UNEXPECTED, E_UNEXPECTED, Completion::Failed},
        CopyReceiptCase{false, true, S_FALSE, S_FALSE, S_FALSE, Completion::Skipped},
        CopyReceiptCase{true, false, S_OK, S_OK, S_OK, Completion::Completed},
        CopyReceiptCase{true, false, S_FALSE, S_FALSE, S_OK, Completion::Completed},
        CopyReceiptCase{true, true, S_FALSE, S_FALSE, S_FALSE, Completion::Skipped},
    };
    for (const auto& test : copyCases)
    {
        auto taskStorage    = std::make_unique<Task>(fileOperations);
        Task& task          = *taskStorage;
        task._operation     = FILESYSTEM_COPY;
        task._executionMode = FolderWindow::FileOperationState::ExecutionMode::BulkItems;
        task._sourcePaths   = {L"C:\\fileops-receipt-status.bin"};
        FileOperations::TransferPlan transfer{};
        transfer.intent                         = FileOperations::TransferIntent::Copy;
        transfer.strategy                       = FileOperations::OperationStrategy::Native;
        transfer.selectedItems                  = {{.providerPath = L"/fileops-receipt-status/source.bin"}};
        transfer.destination.providerFolderPath = L"/fileops-receipt-status/destination";
        task.StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(
            FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(transfer)}}));
        task.InitializeSourceItemResultBuilders();
        task.MarkSourceItemsMutationPossible();
        // This is the per-root decision recorded by FileSystemIssue before the
        // provider reports its independent completion and mutation receipt.
        task._sourceItemResultBuilders.front().explicitSkipObserved = test.explicitSkip;
        const FileSystemItemMutationResult receipt{
            sizeof(FileSystemItemMutationResult), TRUE, test.committed ? TRUE : FALSE, TRUE, FileSystemOwnedStageDisposition::NotApplicable};
        task._dbgCallbackActiveScopeCount.fetch_add(1u, std::memory_order_relaxed);
        const HRESULT observed = task.FileSystemItemCompleted(FILESYSTEM_COPY, 0u, nullptr, nullptr, test.callbackStatus, &receipt, nullptr, nullptr);
        task._dbgCallbackActiveScopeCount.fetch_sub(1u, std::memory_order_relaxed);
        const HRESULT aggregate = task.FinalizeTypedItemResults(test.callbackStatus);
        const auto& terminal    = task._sourceItemResultBuilders.front().terminal;
        if (observed != S_OK || ! terminal || aggregate != test.expectedAggregate || terminal->status != test.expectedItemStatus ||
            terminal->completion != test.expectedCompletion || terminal->sourceDisposition != FileOperations::SourceDisposition::Retained ||
            terminal->publication != (test.committed ? FileOperations::PublicationState::Published : FileOperations::PublicationState::NotPublished))
        {
            AppendLog(std::format(L"Receipt task mismatch: committed={} explicitSkip={} callback=0x{:08X} acknowledgement=0x{:08X} "
                                  L"aggregate=0x{:08X} expected=0x{:08X}.",
                                  test.committed,
                                  test.explicitSkip,
                                  static_cast<unsigned long>(test.callbackStatus),
                                  static_cast<unsigned long>(observed),
                                  static_cast<unsigned long>(aggregate),
                                  static_cast<unsigned long>(test.expectedAggregate)));
            return false;
        }
    }
    constexpr std::array receiptStatuses{
        std::pair{S_OK, false},
        std::pair{S_FALSE, false},
        std::pair{S_FALSE, true},
        std::pair{E_FAIL, false},
        std::pair{HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY), false},
        std::pair{HRESULT_FROM_WIN32(ERROR_CANCELLED), false},
    };
    for (const FileSystemOperation operation : {FILESYSTEM_COPY, FILESYSTEM_MOVE, FILESYSTEM_DELETE})
    {
        // The third variant controls valid no-commit truth. The fourth proves that the
        // production callback/finalizer rejects successful Delete with a retained root.
        for (const unsigned variant : {0u, 1u, 2u, 3u})
        {
            if (variant == 3u && operation != FILESYSTEM_DELETE)
                continue;
            for (const auto& [callbackStatus, explicitSkip] : receiptStatuses)
            {
                for (const bool laterCancel : {false, true})
                {
                    auto taskStorage    = std::make_unique<Task>(fileOperations);
                    Task& task          = *taskStorage;
                    task._operation     = operation;
                    task._executionMode = FolderWindow::FileOperationState::ExecutionMode::BulkItems;
                    task._sourcePaths   = {L"C:\\fileops-receipt-contradiction.bin"};
                    FileOperations::FileOperationPlan plan;
                    if (operation == FILESYSTEM_DELETE)
                    {
                        FileOperations::DeletePlan deletion{};
                        deletion.selectedItems = {{.providerPath = L"/fileops-receipt-contradiction/source.bin"}};
                        plan                   = FileOperations::FileOperationPlan{std::move(deletion)};
                    }
                    else
                    {
                        FileOperations::TransferPlan transfer{};
                        transfer.intent        = operation == FILESYSTEM_MOVE ? FileOperations::TransferIntent::Move : FileOperations::TransferIntent::Copy;
                        transfer.strategy      = FileOperations::OperationStrategy::Native;
                        transfer.selectedItems = {{.providerPath = L"/fileops-receipt-contradiction/source.bin"}};
                        transfer.destination.providerFolderPath = L"/fileops-receipt-contradiction/destination";
                        plan                                    = FileOperations::FileOperationPlan{std::move(transfer)};
                    }
                    task.StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(FileOperations::FileOperationPlanGroup{std::move(plan)}));
                    task.InitializeSourceItemResultBuilders();
                    task.MarkSourceItemsMutationPossible();
                    task._sourceItemResultBuilders.front().explicitSkipObserved = explicitSkip;
                    const FileSystemItemMutationResult receipt{sizeof(FileSystemItemMutationResult),
                                                               TRUE,
                                                               variant == 3u ? TRUE : FALSE,
                                                               variant == 0u ? FALSE : TRUE,
                                                               variant == 1u ? FileSystemOwnedStageDisposition::Published
                                                                             : FileSystemOwnedStageDisposition::NotApplicable};
                    const bool contradictory = variant < 2u;
                    const auto recovery      = FileSystemRouteContract::ClassifyFailedMutation(true, callbackStatus, &receipt);
                    if ((recovery == FileSystemRouteContract::MutationClassification::ContractViolation) != contradictory)
                        return false;
                    task._dbgCallbackActiveScopeCount.fetch_add(1u, std::memory_order_relaxed);
                    const HRESULT acknowledgement = task.FileSystemItemCompleted(operation, 0u, nullptr, nullptr, callbackStatus, &receipt, nullptr, nullptr);
                    task._dbgCallbackActiveScopeCount.fetch_sub(1u, std::memory_order_relaxed);
                    if (laterCancel)
                        task.RequestCancel();
                    const HRESULT aggregate        = task.FinalizeTypedItemResults(callbackStatus);
                    const auto& terminal           = task._sourceItemResultBuilders.front().terminal;
                    const bool skipped             = explicitSkip;
                    const bool canceled            = callbackStatus == HRESULT_FROM_WIN32(ERROR_CANCELLED);
                    const bool successfulCopyNoop  = operation == FILESYSTEM_COPY && variant == 2u && callbackStatus == S_OK;
                    const HRESULT expectedStatus   = contradictory               ? HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)
                                                     : skipped                   ? S_FALSE
                                                     : canceled                  ? HRESULT_FROM_WIN32(ERROR_CANCELLED)
                                                     : successfulCopyNoop        ? S_OK
                                                     : SUCCEEDED(callbackStatus) ? E_UNEXPECTED
                                                                                 : callbackStatus;
                    const auto expectedCompletion  = contradictory        ? FileOperations::ItemCompletion::Indeterminate
                                                     : skipped            ? FileOperations::ItemCompletion::Skipped
                                                     : canceled           ? FileOperations::ItemCompletion::Canceled
                                                     : successfulCopyNoop ? FileOperations::ItemCompletion::Completed
                                                                          : FileOperations::ItemCompletion::Failed;
                    const auto expectedPublication = operation == FILESYSTEM_DELETE ? FileOperations::PublicationState::NotAttempted
                                                     : contradictory                ? FileOperations::PublicationState::Unknown
                                                                                    : FileOperations::PublicationState::NotPublished;
                    const auto expectedSource      = contradictory && operation != FILESYSTEM_COPY ? FileOperations::SourceDisposition::Unknown
                                                                                                   : FileOperations::SourceDisposition::Retained;
                    const auto expectedStage =
                        contradictory ? FileOperations::OwnedStageDisposition::Unknown : FileOperations::OwnedStageDisposition::NotApplicable;
                    if (acknowledgement != S_OK || ! terminal || aggregate != expectedStatus || terminal.value().status != expectedStatus ||
                        terminal.value().completion != expectedCompletion || terminal.value().publication != expectedPublication ||
                        terminal.value().sourceDisposition != expectedSource || terminal.value().ownedStageDisposition != expectedStage)
                    {
                        AppendLog(std::format(L"Receipt contradiction task mismatch: op={} variant={} callback=0x{:08X} explicitSkip={} laterCancel={} "
                                              L"aggregate=0x{:08X} expected=0x{:08X}",
                                              static_cast<unsigned>(operation),
                                              variant,
                                              static_cast<unsigned long>(callbackStatus),
                                              explicitSkip,
                                              laterCancel,
                                              static_cast<unsigned long>(aggregate),
                                              static_cast<unsigned long>(expectedStatus)));
                        return false;
                    }
                }
            }
        }
    }
    return true;
}

// The Dummy provider's native Move and bulk Delete mutate before entering its existing
// cancellation-aware bandwidth wait, then return cancellation before FileSystemItemCompleted.
// This runs that real provider/ExecuteOperation path with a host-side 1 B/s test limit; the
// dedicated provider namespace is cleaned and no provider configuration is changed.
[[nodiscard]] bool RunFileOperationCanceledProviderNullReceiptSelfTest(FolderWindow::FileOperationState& fileOperations,
                                                                       const wil::com_ptr<IFileSystem>& dummyFileSystem,
                                                                       const FileOperations::QualifiedEndpoint& dummyEndpoint,
                                                                       const std::wstring_view runToken) noexcept
{
    if (! dummyFileSystem || runToken.empty())
        return false;

    using Task = FolderWindow::FileOperationState::Task;
    wil::com_ptr<IFileSystemIO> io;
    if (FAILED(dummyFileSystem->QueryInterface(IID_PPV_ARGS(io.addressof()))) || ! io)
        return false;

    const std::wstring root            = L"/fileops-canceled-null-receipt-" + std::wstring(runToken);
    const std::wstring moveFolder      = root + L"/move";
    const std::wstring moveDestination = moveFolder + L"/destination";
    const std::wstring moveSource      = moveFolder + L"/source.bin";
    const std::wstring movedSource     = moveDestination + L"/source.bin";
    const std::wstring deleteFolder    = root + L"/delete";
    const std::wstring deleteSource    = deleteFolder + L"/source.bin";
    const auto cleanup =
        wil::scope_exit([&]() noexcept { static_cast<void>(dummyFileSystem->DeleteItem(root.c_str(), FILESYSTEM_FLAG_RECURSIVE, nullptr, nullptr, nullptr)); });
    static_cast<void>(dummyFileSystem->DeleteItem(root.c_str(), FILESYSTEM_FLAG_RECURSIVE, nullptr, nullptr, nullptr));
    if (! FileOperationItemResultReducerSelfTestInternal::EnsureFolder(dummyFileSystem.get(), root) ||
        ! FileOperationItemResultReducerSelfTestInternal::EnsureFolder(dummyFileSystem.get(), moveFolder) ||
        ! FileOperationItemResultReducerSelfTestInternal::EnsureFolder(dummyFileSystem.get(), moveDestination) ||
        ! FileOperationItemResultReducerSelfTestInternal::EnsureFolder(dummyFileSystem.get(), deleteFolder) ||
        ! FileOperationItemResultReducerSelfTestInternal::WriteTextFile(dummyFileSystem.get(), moveSource, "move-payload") ||
        ! FileOperationItemResultReducerSelfTestInternal::WriteTextFile(dummyFileSystem.get(), deleteSource, "delete-payload"))
    {
        AppendLog(L"Canceled-provider fixture: failed to create its provider namespace or payload files.");
        return false;
    }

    const auto exists = [&](const std::wstring& path) noexcept
    {
        unsigned long attributes = 0u;
        return SUCCEEDED(io->GetAttributes(path.c_str(), &attributes));
    };
    const auto executeAndCancelAfterMutation = [&](Task& task, const auto& mutationVisible) noexcept
    {
        // Direct executor fixtures must cross the same gate as ThreadMain before entering
        // the provider; receipt-less completion must not be classified as never started.
        task.MarkSourceItemsMutationPossible();
        std::atomic<HRESULT> operationHr{E_PENDING};
        std::atomic<HRESULT> finalHr{E_PENDING};
        std::atomic<bool> finished{false};
        std::jthread worker([&]() noexcept
        {
            [[maybe_unused]] auto coInit = wil::CoInitializeEx_failfast();
            const HRESULT hr             = task.ExecuteOperation();
            operationHr.store(hr, std::memory_order_release);
            finalHr.store(task.FinalizeTypedItemResults(hr), std::memory_order_release);
            finished.store(true, std::memory_order_release);
        });

        bool observedMutation    = false;
        const ULONGLONG deadline = GetTickCount64() + static_cast<ULONGLONG>(SelfTest::Scale(std::chrono::milliseconds{10'000}).count());
        while (! finished.load(std::memory_order_acquire) && GetTickCount64() < deadline)
        {
            if (mutationVisible())
            {
                observedMutation = true;
                task.RequestCancel();
                break;
            }
            Sleep(5u);
        }
        if (! observedMutation)
            task.RequestCancel();
        if (worker.joinable())
            worker.join();

        const FileOperations::FileOperationItemResult* item =
            task._sourceItemResultBuilders.size() == 1u && task._sourceItemResultBuilders.front().terminal.has_value()
                ? std::addressof(task._sourceItemResultBuilders.front().terminal.value())
                : nullptr;
        const bool axesMatch =
            item != nullptr && item->completion == FileOperations::ItemCompletion::Canceled && item->status == HRESULT_FROM_WIN32(ERROR_CANCELLED) &&
            (task._operation == FILESYSTEM_MOVE
                 ? item->publication == FileOperations::PublicationState::Unknown && item->sourceDisposition == FileOperations::SourceDisposition::Unknown
                 : item->publication == FileOperations::PublicationState::NotAttempted &&
                       item->sourceDisposition == FileOperations::SourceDisposition::Unknown);
        const bool matches =
            observedMutation && operationHr.load(std::memory_order_acquire) == HRESULT_FROM_WIN32(ERROR_CANCELLED) &&
            finalHr.load(std::memory_order_acquire) == HRESULT_FROM_WIN32(ERROR_CANCELLED) && axesMatch &&
            task._itemCompletedCallbackCount.load(std::memory_order_acquire) == 0u && ! task._sourceItemResultBuilders.front().mutation.has_value() &&
            FileSystemRouteContract::ClassifyFailedMutation(true, item->status, nullptr) == FileSystemRouteContract::MutationClassification::Indeterminate;
        if (! matches)
            AppendLog(std::format(L"Canceled-provider mismatch: op={} mutationObserved={} operation=0x{:08X} aggregate=0x{:08X} callbacks={} "
                                  L"receiptPresent={} axesMatch={} pub/source/completion={}/{}/{} item=0x{:08X}",
                                  static_cast<unsigned>(task._operation),
                                  observedMutation,
                                  static_cast<unsigned long>(operationHr.load(std::memory_order_acquire)),
                                  static_cast<unsigned long>(finalHr.load(std::memory_order_acquire)),
                                  task._itemCompletedCallbackCount.load(std::memory_order_acquire),
                                  task._sourceItemResultBuilders.front().mutation.has_value(),
                                  axesMatch,
                                  item ? static_cast<unsigned>(item->publication) : UINT_MAX,
                                  item ? static_cast<unsigned>(item->sourceDisposition) : UINT_MAX,
                                  item ? static_cast<unsigned>(item->completion) : UINT_MAX,
                                  static_cast<unsigned long>(item ? item->status : E_PENDING)));
        else
            AppendLog(std::format(L"Canceled-provider witness: op={} mutationObserved=true callbacks=0 receiptPresent=false "
                                  L"pub/source/completion={}/{}/{} item=0x{:08X}",
                                  static_cast<unsigned>(task._operation),
                                  static_cast<unsigned>(item->publication),
                                  static_cast<unsigned>(item->sourceDisposition),
                                  static_cast<unsigned>(item->completion),
                                  static_cast<unsigned long>(item->status)));
        if (! matches)
            return false;

        // The task ends canceled, but its root's outcome is unknown: the production completed
        // summary says so and carries a warning, so auto-dismiss never removes the card silently.
        task._taskId = 0x7E57'CA11'0000'0000ull + static_cast<uint64_t>(task._operation);
        task._resultHr.store(finalHr.load(std::memory_order_acquire), std::memory_order_release);
        fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
        const bool summaryMatches = summary.resultHr == HRESULT_FROM_WIN32(ERROR_CANCELLED) && summary.indeterminateItemCount == 1u &&
                                    summary.resultSummary == LoadStringResource(nullptr, IDS_FILEOPS_RESULT_UNKNOWN) && summary.warningCount == 1u &&
                                    summary.errorCount == 0u &&
                                    summary.lastDiagnosticMessage == LoadStringResource(nullptr, IDS_FILEOPS_DIAG_CANCELED_OUTCOME_UNKNOWN) &&
                                    ! IsAutoDismissableFileOperationCompletion(summary.resultHr, summary.warningCount, summary.errorCount);
        AppendLog(std::format(L"Canceled-provider summary: op={} hr=0x{:08X} indeterminate={} warnings={} errors={} summary='{}' message='{}' {}",
                              static_cast<unsigned>(task._operation),
                              static_cast<unsigned long>(summary.resultHr),
                              summary.indeterminateItemCount,
                              summary.warningCount,
                              summary.errorCount,
                              summary.resultSummary,
                              summary.lastDiagnosticMessage,
                              summaryMatches ? L"kept" : L"MISMATCH"));
        return summaryMatches;
    };

    FileOperations::TransferPlan movePlan{};
    movePlan.intent                         = FileOperations::TransferIntent::Move;
    movePlan.strategy                       = FileOperations::OperationStrategy::Native;
    movePlan.sourceEndpoint                 = dummyEndpoint;
    movePlan.destinationEndpoint            = dummyEndpoint;
    movePlan.selectedItems                  = {{.providerPath = moveSource}};
    movePlan.destination.providerFolderPath = moveDestination;
    auto moveTaskStorage                    = std::make_unique<Task>(fileOperations);
    Task& moveTask                          = *moveTaskStorage;
    moveTask.StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(
        FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(movePlan)}}));
    moveTask._operation             = FILESYSTEM_MOVE;
    moveTask._executionMode         = FolderWindow::FileOperationState::ExecutionMode::PerItem;
    moveTask._fileSystem            = dummyFileSystem;
    moveTask._sourcePaths           = {std::filesystem::path(moveSource)};
    moveTask._perItemMaxConcurrency = 1u;
    moveTask.InitializeAdmissionInputs(moveTask.LoadPlans(), {.fileSystem = dummyFileSystem, .folder = std::filesystem::path(moveDestination)});
    moveTask._sourcePathAttributesHint = {FILE_ATTRIBUTE_NORMAL};
    moveTask.InitializeSourceItemResultBuilders();
    moveTask.SetDesiredSpeedLimit(1u);
    if (! executeAndCancelAfterMutation(moveTask, [&]() noexcept { return ! exists(moveSource) && exists(movedSource); }))
        return false;

    FileOperations::DeletePlan deletePlan{};
    deletePlan.endpoint      = dummyEndpoint;
    deletePlan.mode          = FileOperations::DeleteMode::Recycle;
    deletePlan.selectedItems = {{.providerPath = deleteSource}};
    auto deleteTaskStorage   = std::make_unique<Task>(fileOperations);
    Task& deleteTask         = *deleteTaskStorage;
    deleteTask.StorePlans(std::make_shared<const FileOperations::FileOperationPlanGroup>(
        FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(deletePlan)}}));
    deleteTask._operation     = FILESYSTEM_DELETE;
    deleteTask._executionMode = FolderWindow::FileOperationState::ExecutionMode::BulkItems;
    deleteTask._fileSystem    = dummyFileSystem;
    deleteTask._sourcePaths   = {std::filesystem::path(deleteSource)};
    deleteTask._flags         = FILESYSTEM_FLAG_USE_RECYCLE_BIN;
    deleteTask.InitializeAdmissionInputs(deleteTask.LoadPlans(), {.fileSystem = dummyFileSystem, .folder = std::filesystem::path(deleteFolder)});
    deleteTask._sourcePathAttributesHint = {FILE_ATTRIBUTE_NORMAL};
    deleteTask.InitializeSourceItemResultBuilders();
    deleteTask.SetDesiredSpeedLimit(1u);
    return executeAndCancelAfterMutation(deleteTask, [&]() noexcept { return ! exists(deleteSource); });
}

// The per-item Copy/Move/Delete executor crosses the mutation gate one selected root at a time,
// when it dispatches that root; bulk and rename executors keep the task-wide gate. Through the
// gate that ThreadMain enters and the dense finalizer, a root never dispatched before a cancel, or
// before a sibling's failure stops the run, is untouched (NotAttempted/Retained/Canceled), while a
// dispatched root with no receipt stays cautious and a root's own terminal truth is kept. A setup
// failure before any dispatch, with no cancel, still fails every root.
[[nodiscard]] bool RunFileOperationUndispatchedRootGateTaskSelfTest(FolderWindow::FileOperationState& fileOperations) noexcept
{
    using Task          = FolderWindow::FileOperationState::Task;
    using ExecutionMode = FolderWindow::FileOperationState::ExecutionMode;
    using FileOperations::ItemCompletion;
    using FileOperations::PublicationState;
    using FileOperations::SourceDisposition;

    enum class Stop : uint8_t
    {
        UserCancel,        // the user/host canceled while root 1 was in flight
        FailureCancelTask, // root 1 failed; the concurrent scheduler's CancelTask policy requested cancel
        FailureSequential, // root 1 failed; the sequential loop stopped without a cancel request
        SetupFailure,      // ExecuteOperation failed before dispatching any root, with no cancel
    };

    const HRESULT canceled     = HRESULT_FROM_WIN32(ERROR_CANCELLED);
    const HRESULT accessDenied = HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    const auto run             = [&](const FileSystemOperation operation, const ExecutionMode mode, const Stop stop) noexcept
    {
        auto taskStorage    = std::make_unique<Task>(fileOperations);
        Task& task          = *taskStorage;
        task._operation     = operation;
        task._executionMode = mode;
        task._sourcePaths   = {std::filesystem::path(L"C:\\fileops-gate-0.bin"),
                               std::filesystem::path(L"C:\\fileops-gate-1.bin"),
                               std::filesystem::path(L"C:\\fileops-gate-2.bin"),
                               std::filesystem::path(L"C:\\fileops-gate-3.bin")};
        task.InitializeSourceItemResultBuilders();
        task.EnterSourceItemsMutationGate();
        const bool perRoot = mode == ExecutionMode::PerItem && operation != FILESYSTEM_RENAME;
        if (perRoot && stop != Stop::SetupFailure)
        {
            // QualifiedItemPolicy::Process marks each root it dispatches; roots 2 and 3 never are.
            task.MarkSourceItemMutationPossible(0u);
            task.MarkSourceItemMutationPossible(1u);
        }
        else if (operation == FILESYSTEM_RENAME && stop != Stop::SetupFailure)
        {
            // A scheduled rename crosses its task-wide gate when preflight hands off the mutation schedule.
            task.MarkSourceItemsMutationPossible();
        }

        FileOperations::FileOperationItemResult finished{};
        finished.sourceIndex       = 0u;
        finished.finalSourcePath   = task._sourcePaths[0].native();
        finished.publication       = operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::Published;
        finished.sourceDisposition = operation == FILESYSTEM_COPY ? SourceDisposition::Retained : SourceDisposition::Removed;
        finished.completion        = ItemCompletion::Completed;
        finished.verification      = FileOperations::VerificationState::NotApplicable;
        finished.status            = S_OK;
        FileOperations::FileOperationItemResult failed{};
        failed.sourceIndex       = 1u;
        failed.finalSourcePath   = task._sourcePaths[1].native();
        failed.publication       = operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::NotPublished;
        failed.sourceDisposition = SourceDisposition::Retained;
        failed.completion        = ItemCompletion::Failed;
        failed.verification      = FileOperations::VerificationState::NotApplicable;
        failed.status            = accessDenied;
        const bool failure       = stop == Stop::FailureCancelTask || stop == Stop::FailureSequential;
        const bool stored        = stop == Stop::SetupFailure || (task.StoreTypedItemResult(finished) && (! failure || task.StoreTypedItemResult(failed)));

        if (stop == Stop::UserCancel || stop == Stop::FailureCancelTask)
            task.RequestCancel();
        const HRESULT finalHr = task.FinalizeTypedItemResults(stop == Stop::UserCancel ? canceled : accessDenied);

        const PublicationState unknownPublication = operation == FILESYSTEM_DELETE ? PublicationState::NotAttempted : PublicationState::Unknown;
        const SourceDisposition unknownSource     = operation == FILESYSTEM_COPY ? SourceDisposition::Retained : SourceDisposition::Unknown;
        const auto expectItem = [&](size_t index, PublicationState publication, SourceDisposition source, ItemCompletion completion, HRESULT status) noexcept
        {
            const std::optional<FileOperations::FileOperationItemResult>& item =
                index < task._sourceItemResultBuilders.size() ? task._sourceItemResultBuilders[index].terminal : std::nullopt;
            const bool matches = item.has_value() && item->publication == publication && item->sourceDisposition == source && item->completion == completion &&
                                 item->status == status;
            if (! matches)
                AppendLog(std::format(L"Mutation gate mismatch: op={} mode={} stop={} root={}; expected pub/source/completion={}/{}/{} hr=0x{:08X}; "
                                      L"actual={}/{}/{} hr=0x{:08X}",
                                      static_cast<unsigned>(operation),
                                      static_cast<unsigned>(mode),
                                      static_cast<unsigned>(stop),
                                      index,
                                      static_cast<unsigned>(publication),
                                      static_cast<unsigned>(source),
                                      static_cast<unsigned>(completion),
                                      static_cast<unsigned long>(status),
                                      item ? static_cast<unsigned>(item->publication) : UINT_MAX,
                                      item ? static_cast<unsigned>(item->sourceDisposition) : UINT_MAX,
                                      item ? static_cast<unsigned>(item->completion) : UINT_MAX,
                                      static_cast<unsigned long>(item ? item->status : E_PENDING)));
            return matches;
        };
        // One finished root plus canceled or failed roots make the task partial, never
        // indeterminate; a setup failure fails every root.
        const bool taskHrMatches = stop == Stop::SetupFailure ? FAILED(finalHr) && finalHr != HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)
                                                              : finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY);
        if (! stored || ! taskHrMatches)
            AppendLog(std::format(L"Mutation gate mismatch: op={} mode={} stop={} stored={} task hr=0x{:08X}",
                                  static_cast<unsigned>(operation),
                                  static_cast<unsigned>(mode),
                                  static_cast<unsigned>(stop),
                                  stored,
                                  static_cast<unsigned long>(finalHr)));
        if (stop == Stop::SetupFailure)
        {
            bool passed = stored && taskHrMatches;
            for (size_t index = 0u; passed && index < task._sourcePaths.size(); ++index)
                passed = expectItem(index, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Failed, accessDenied);
            return passed;
        }
        bool passed = stored && taskHrMatches && expectItem(0u, finished.publication, finished.sourceDisposition, ItemCompletion::Completed, S_OK) &&
                      (failure ? expectItem(1u, failed.publication, SourceDisposition::Retained, ItemCompletion::Failed, accessDenied)
                               : expectItem(1u, unknownPublication, unknownSource, ItemCompletion::Canceled, canceled));
        for (size_t index = 2u; passed && index < task._sourcePaths.size(); ++index)
        {
            // Never dispatched: another root's failure status is never this root's own.
            passed = perRoot ? expectItem(index, PublicationState::NotAttempted, SourceDisposition::Retained, ItemCompletion::Canceled, canceled)
                             : expectItem(index, unknownPublication, unknownSource, ItemCompletion::Canceled, canceled);
        }
        if (passed && perRoot && failure && operation != FILESYSTEM_DELETE)
        {
            // A root failure stopped the run, nobody canceled: the production completed summary names
            // the stop with its counts, never "Canceled" or plain success, and the never-reached
            // roots kept their sources without counting as a Move downgrade.
            task._taskId = 0x7E57'57A7'0000'0000ull + (static_cast<uint64_t>(operation) << 8u) + static_cast<uint64_t>(stop);
            task._resultHr.store(finalHr, std::memory_order_release);
            fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
            const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
            fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
            const std::wstring expected =
                FormatStringResource(nullptr,
                                     operation == FILESYSTEM_COPY ? IDS_FMT_FILEOPS_RESULT_STOPPED_COPIED : IDS_FMT_FILEOPS_RESULT_STOPPED_MOVED,
                                     1ul,
                                     static_cast<unsigned long>(task._sourcePaths.size()));
            passed = summary.resultSummary == expected && summary.indeterminateItemCount == 0u && summary.canceledRetainedSourceCount == 2u &&
                     summary.retainedSourceCount == (operation == FILESYSTEM_COPY ? 4u : 3u) &&
                     ! IsAutoDismissableFileOperationCompletion(summary.resultHr, summary.warningCount, summary.errorCount);
            if (! passed)
                AppendLog(std::format(L"Mutation gate summary mismatch: op={} stop={} summary='{}' expected='{}' indeterminate={} retained={} "
                                      L"canceledRetained={} warnings={} errors={}",
                                      static_cast<unsigned>(operation),
                                      static_cast<unsigned>(stop),
                                      summary.resultSummary,
                                      expected,
                                      summary.indeterminateItemCount,
                                      summary.retainedSourceCount,
                                      summary.canceledRetainedSourceCount,
                                      summary.warningCount,
                                      summary.errorCount));
        }
        return passed;
    };

    for (const FileSystemOperation operation : {FILESYSTEM_COPY, FILESYSTEM_MOVE, FILESYSTEM_DELETE})
    {
        for (const Stop stop : {Stop::UserCancel, Stop::FailureCancelTask, Stop::FailureSequential, Stop::SetupFailure})
        {
            if (! run(operation, ExecutionMode::PerItem, stop))
                return false;
        }
    }
    // A previous leaf was copied and explicitly kept. Cancel on the next leaf must
    // show that copy, without inventing a moved file or an undiscovered remainder.
    for (const bool folder : {false, true})
    {
        auto storage        = std::make_unique<Task>(fileOperations);
        Task& task          = *storage;
        task._taskId        = 0x7E57'57A7'1000'0000ull + static_cast<uint64_t>(folder);
        task._operation     = FILESYSTEM_MOVE;
        task._executionMode = ExecutionMode::PerItem;
        task._sourcePaths   = {std::filesystem::path(L"C:\\kept-source")};
        if (! folder)
            task._sourcePaths.emplace_back(L"C:\\untouched-source");
        task.InitializeSourceItemResultBuilders();
        task.EnterSourceItemsMutationGate();
        task.MarkSourceItemMutationPossible(0u);
        FileOperations::FileOperationItemResult kept{};
        kept.sourceIndex       = 0u;
        kept.finalSourcePath   = task._sourcePaths.front().native();
        kept.publication       = PublicationState::Published;
        kept.sourceDisposition = SourceDisposition::Retained;
        kept.completion        = folder ? ItemCompletion::Canceled : ItemCompletion::Completed;
        kept.status            = folder ? canceled : S_OK;
        kept.verification      = FileOperations::VerificationState::NotApplicable;
        if (folder)
        {
            kept.walkedOutcomes.emplace();
            kept.walkedOutcomes->copiedSourceRetained      = 1u;
            kept.walkedOutcomes->intentionalSourceRetained = 1u;
        }
        else
        {
            task._copyOnlyMoveDisclosed = true;
            kept.strategy               = FileOperations::OperationStrategy::CopyOnly;
        }
        if (! task.StoreTypedItemResult(kept))
            return false;
        task.RequestCancel();
        task._resultHr.store(task.FinalizeTypedItemResults(canceled), std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
        if (! summary.stoppedByUser || summary.warningCount != 0u || summary.errorCount != 0u ||
            ! summary.resultSummary.contains(FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_KEPT, 1ull)) ||
            summary.resultSummary.contains(FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_MOVED, 0ull)) ||
            summary.resultSummary.contains(FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_REMAINING, 1ull)) == folder)
        {
            AppendLog(std::format(L"Stopped Move lost retained copy or invented a remainder (folder={}, result='{}').", folder, summary.resultSummary));
            return false;
        }
    }

    for (const bool known : {true, false})
    {
        auto storage        = std::make_unique<Task>(fileOperations);
        Task& task          = *storage;
        task._taskId        = 0x7E57'57A7'2000'0000ull + static_cast<uint64_t>(known);
        task._operation     = FILESYSTEM_COPY;
        task._executionMode = ExecutionMode::PerItem;
        task._sourcePaths   = {std::filesystem::path(L"C:\\canceled-folder")};
        task.InitializeSourceItemResultBuilders();
        task.EnterSourceItemsMutationGate();
        task.MarkSourceItemMutationPossible(0u);
        FileOperations::FileOperationItemResult item{};
        item.sourceIndex       = 0u;
        item.finalSourcePath   = task._sourcePaths.front().native();
        item.publication       = known ? PublicationState::Published : PublicationState::Unknown;
        item.sourceDisposition = SourceDisposition::Retained;
        item.completion        = ItemCompletion::Canceled;
        item.status            = canceled;
        item.walkedOutcomes    = FileOperations::FileOperationWorkOutcomes{.completed = 2u, .failed = 1u, .indeterminate = known ? 0u : 1u};
        if (! task.StoreTypedItemResult(item))
            return false;
        task.RequestCancel();
        task._resultHr.store(task.FinalizeTypedItemResults(canceled), std::memory_order_release);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
        const HRESULT expected   = HRESULT_FROM_WIN32(known ? ERROR_PARTIAL_COPY : ERROR_IO_INCOMPLETE);
        const auto copied        = FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_COPIED, 2ull);
        const auto failed        = FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_FAILED, 1ull);
        const bool captionAgrees = known ? summary.resultSummary.contains(copied) && summary.resultSummary.contains(failed)
                                         : summary.resultSummary == LoadStringResource(nullptr, IDS_FILEOPS_RESULT_UNKNOWN);
        if (summary.resultHr != expected || summary.stoppedByUser || summary.quietUserChoice || summary.completedWorkItemCount != 2u ||
            summary.failedWorkItemCount != 1u || summary.warningCount + summary.errorCount == 0u || ! captionAgrees)
        {
            AppendLog(std::format(L"Canceled folder lost its failed work or unknown outcome (known={}, result='{}').", known, summary.resultSummary));
            return false;
        }
    }

    return run(FILESYSTEM_DELETE, ExecutionMode::BulkItems, Stop::UserCancel) && run(FILESYSTEM_RENAME, ExecutionMode::PerItem, Stop::UserCancel);
}

// I30 model#6 (owner default): a dispatched root that consumed a descendant Skip without a receipt
// keeps its unknown axes, but the Skip is its terminal cause. Like a Canceled item, it does not make
// the task "Outcome unknown": the task completes with skipped items (S_FALSE).
[[nodiscard]] bool RunFileOperationSkippedUnknownAxesTaskSelfTest(FolderWindow::FileOperationState& fileOperations) noexcept
{
    using Task = FolderWindow::FileOperationState::Task;
    using FileOperationItemResultReducer::ExecutionPhase;
    using FileOperationItemResultReducer::ReceiptState;
    for (const FileSystemOperation operation : {FILESYSTEM_MOVE, FILESYSTEM_DELETE})
    {
        auto taskStorage    = std::make_unique<Task>(fileOperations);
        Task& task          = *taskStorage;
        task._operation     = operation;
        task._executionMode = FolderWindow::FileOperationState::ExecutionMode::PerItem;
        task._sourcePaths   = {std::filesystem::path(L"C:\\fileops-skipped-unknown-axes.bin")};
        task.InitializeSourceItemResultBuilders();
        task.EnterSourceItemsMutationGate();
        task.MarkSourceItemMutationPossible(0u);

        // The qualified executor stores exactly this reduction for a partial child Skip with no receipt.
        FileOperationItemResultReducer::Input input{};
        input.operation      = operation;
        input.phase          = ExecutionPhase::MutationPossible;
        input.receiptState   = ReceiptState::Missing;
        input.status         = S_FALSE;
        const auto reduction = FileOperationItemResultReducer::ReduceProviderReceipt(input, false, true);
        FileOperations::FileOperationItemResult skipped{};
        skipped.sourceIndex       = 0u;
        skipped.finalSourcePath   = task._sourcePaths[0].native();
        skipped.publication       = reduction.publication;
        skipped.sourceDisposition = reduction.sourceDisposition;
        skipped.completion        = reduction.completion;
        skipped.status            = reduction.status;
        skipped.verification      = FileOperations::VerificationState::NotApplicable;
        const bool stored         = task.StoreTypedItemResult(skipped);
        const HRESULT finalHr     = task.FinalizeTypedItemResults(S_OK);

        const std::optional<FileOperations::FileOperationItemResult>& item = task._sourceItemResultBuilders.front().terminal;
        const bool axesKept =
            item.has_value() && item->completion == FileOperations::ItemCompletion::Skipped && item->status == S_FALSE &&
            item->sourceDisposition == FileOperations::SourceDisposition::Unknown &&
            item->publication == (operation == FILESYSTEM_DELETE ? FileOperations::PublicationState::NotAttempted : FileOperations::PublicationState::Unknown);

        task._taskId = 0x7E57'5C1F'0000'0000ull + static_cast<uint64_t>(operation);
        task._resultHr.store(finalHr, std::memory_order_release);
        fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
        const auto summary = fileOperations.DebugRecordCompletedTaskForSelfTest(task);
        fileOperations.DebugRemoveDiagnosticsForTask(task._taskId);
        const bool summaryMatches = summary.resultHr == S_FALSE && summary.indeterminateItemCount == 0u && summary.unknownSourceCount == 1u &&
                                    summary.unknownPublicationItemCount == (operation == FILESYSTEM_DELETE ? 0u : 1u) &&
                                    summary.resultSummary == LoadStringResource(nullptr, IDS_FILEOPS_RESULT_SKIPPED);
        AppendLog(std::format(L"Skipped unknown-axes task: op={} stored={} final=0x{:08X} axesKept={} summaryHr=0x{:08X} indeterminate={} "
                              L"unknownSource={} unknownPublication={} summary='{}' {}",
                              static_cast<unsigned>(operation),
                              stored,
                              static_cast<unsigned long>(finalHr),
                              axesKept,
                              static_cast<unsigned long>(summary.resultHr),
                              summary.indeterminateItemCount,
                              summary.unknownSourceCount,
                              summary.unknownPublicationItemCount,
                              summary.resultSummary,
                              stored && finalHr == S_FALSE && axesKept && summaryMatches ? L"ok" : L"MISMATCH"));
        if (! stored || finalHr != S_FALSE || ! axesKept || ! summaryMatches)
            return false;
    }
    return true;
}

// I30 x-arch#3: a partial Move's task.result text is built from the typed source dispositions. A
// fully moved root next to a failed one must not be described as "source preserved".
[[nodiscard]] bool RunFileOperationPartialMoveResultMessageSelfTest(FolderWindow::FileOperationState& fileOperations) noexcept
{
    using Task          = FolderWindow::FileOperationState::Task;
    auto taskStorage    = std::make_unique<Task>(fileOperations);
    Task& task          = *taskStorage;
    task._operation     = FILESYSTEM_MOVE;
    task._executionMode = FolderWindow::FileOperationState::ExecutionMode::PerItem;
    task._sourcePaths   = {std::filesystem::path(L"C:\\fileops-partial-move-0.bin"), std::filesystem::path(L"C:\\fileops-partial-move-1.bin")};
    task.InitializeSourceItemResultBuilders();
    task.EnterSourceItemsMutationGate();
    task.MarkSourceItemMutationPossible(0u);
    task.MarkSourceItemMutationPossible(1u);

    FileOperations::FileOperationItemResult moved{};
    moved.sourceIndex       = 0u;
    moved.finalSourcePath   = task._sourcePaths[0].native();
    moved.publication       = FileOperations::PublicationState::Published;
    moved.sourceDisposition = FileOperations::SourceDisposition::Removed;
    moved.completion        = FileOperations::ItemCompletion::Completed;
    moved.verification      = FileOperations::VerificationState::NotRequested;
    moved.status            = S_OK;
    FileOperations::FileOperationItemResult failed{};
    failed.sourceIndex       = 1u;
    failed.finalSourcePath   = task._sourcePaths[1].native();
    failed.publication       = FileOperations::PublicationState::NotPublished;
    failed.sourceDisposition = FileOperations::SourceDisposition::Retained;
    failed.completion        = FileOperations::ItemCompletion::Failed;
    failed.verification      = FileOperations::VerificationState::NotRequested;
    failed.status            = HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    const bool stored        = task.StoreTypedItemResult(moved) && task.StoreTypedItemResult(failed);
    const HRESULT finalHr    = task.FinalizeTypedItemResults(HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED));
    const std::wstring text  = task.FormatPartialMoveResultMessage(1ul, 2ul, 4096u, 8192u);
    const bool matches       = stored && finalHr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && text.find(L"source preserved") == std::wstring::npos &&
                               text.find(L"moved=1, kept=1, unknown=0") != std::wstring::npos;
    AppendLog(std::format(L"Partial Move task.result text: stored={} final=0x{:08X} text='{}' {}",
                          stored,
                          static_cast<unsigned long>(finalHr),
                          text,
                          matches ? L"ok" : L"MISMATCH"));
    return matches;
}

// Prove two schedules without equating visible destination bytes with terminal completion. One
// worker finishes two roots before its blocker; two workers start directly at two blockers. The
// live builder witnesses prove the completed prefix and occupied slots before Cancel. An open
// parallel prompt can hold a published sibling's cancellation callback, so a timed settle cannot
// establish that sibling's completion. Both schedules must leave later roots untouched.
[[nodiscard]] bool RunFileOpsPerItemCancelUndispatchedRootsChecks(SelfTestState& state,
                                                                  const FileSystemOperation operation,
                                                                  const unsigned int concurrency) noexcept
{
    using Task                    = FolderWindow::FileOperationState::Task;
    using Summary                 = FolderWindow::FileOperationState::CompletedTaskSummary;
    const bool move               = operation == FILESYSTEM_MOVE;
    const std::wstring_view label = move ? L"Move" : L"Copy";
    constexpr size_t kRootCount   = 8u;
    const size_t firstBlocker     = concurrency == 1u ? 2u : 0u;
    const size_t lastBlocker      = firstBlocker + concurrency - 1u;
    const auto reject             = [&](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Per-item cancel {} workers={}: {}", label, concurrency, reason));
        return false;
    };

    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    wil::com_ptr<IFileSystemIO> io;
    if ((concurrency != 1u && concurrency != 2u) || (operation != FILESYSTEM_COPY && ! move) || ! folder || ! operations || ! state.fsLocal ||
        ! state.infoLocal || ! state.fsLocal.try_query_to(io.put()) || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"Local endpoint or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const HWND originalPopup = operations->GetPopupHwndForSelfTest();
    const auto root          = state.tempRoot / (move ? L"per-item-cancel-move" : L"per-item-cancel-copy");
    const auto sourceRoot    = root / L"source";
    const auto destination   = root / L"destination";

    std::string originalLocalConfiguration;
    if (! BackupPluginConfiguration(state.infoLocal.get(), originalLocalConfiguration))
        return reject(L"Local configuration backup unavailable");
    const bool localConfigDirty = state.localConfigDirty;
    const std::wstring localPluginId(kPluginIdLocal);
    const auto configEntry = g_settings.plugins.configurationByPluginId.find(localPluginId);
    std::optional<Common::Settings::JsonValue> originalSettingsConfiguration;
    if (configEntry != g_settings.plugins.configurationByPluginId.end())
        originalSettingsConfiguration = configEntry->second;
    const bool verify          = EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy;
    const bool autoDismiss     = operations->GetAutoDismissSuccess();
    const bool queueNewTasks   = operations->GetQueueNewTasks();
    const bool autoAccept      = HostGetAutoAcceptPrompts();
    const auto promptOverride  = HostGetTestPromptResultOverride();
    const auto restoreSettings = wil::scope_exit([&]() noexcept
    {
        static_cast<void>(SetPluginConfiguration(state.infoLocal.get(), originalLocalConfiguration));
        state.localConfigDirty = localConfigDirty;
        if (originalSettingsConfiguration.has_value())
            g_settings.plugins.configurationByPluginId[localPluginId] = originalSettingsConfiguration.value();
        else
            g_settings.plugins.configurationByPluginId.erase(localPluginId);
        EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = verify;
        HostSetAutoAcceptPrompts(autoAccept);
        if (promptOverride == HOST_PROMPT_RESULT_NONE)
            HostClearTestPromptResultOverride();
        else
            HostSetTestPromptResultOverride(promptOverride);
        operations->SetQueueNewTasks(queueNewTasks);
        operations->SetAutoDismissSuccess(autoDismiss);
        static_cast<void>(operations->DebugFlushPendingSettingsSaveForSelfTest(5'000u));
    });
    std::optional<uint64_t> taskId;
    bool passed = false;
    // Join the worker before callbacks, configuration or owned trees unwind; keep a failed tree.
    auto drain = wil::scope_exit([&]() noexcept
    {
        if (auto* live = taskId.has_value() ? operations->FindTask(taskId.value()) : nullptr)
            live->RequestCancel();
        const bool quiet = CancelOutstandingSelfTestOperations(operations);
        if (! quiet)
            operations->Shutdown();
        if (taskId.has_value())
        {
            operations->DismissCompletedTask(taskId.value());
            operations->DebugRemoveDiagnosticsForTask(taskId.value());
            state.completedTasks.erase(taskId.value());
        }
        if (! originalPopup && operations->GetPopupHwndForSelfTest())
            operations->DebugResetPopupForSelfTest();
        if (passed && quiet)
            static_cast<void>(SelfTest::RemoveAll(root));
        else
            state.retainTempRootOnFailure = true;
    });

    const char* configuration = concurrency == 1u ? R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":1,"deleteMaxConcurrency":1})json"
                                                  : R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":2,"deleteMaxConcurrency":1})json";
    if (! SetPluginConfiguration(state.infoLocal.get(), configuration))
        return reject(L"explicit Local worker configuration unavailable");
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;
    HostSetAutoAcceptPrompts(false);
    HostClearTestPromptResultOverride();
    operations->SetAutoDismissSuccess(false);
    operations->SetQueueNewTasks(false);

    std::vector<std::filesystem::path> sources;
    sources.reserve(kRootCount);
    if (! RecreateEmptyDirectory(root) || ! RecreateEmptyDirectory(sourceRoot) || ! RecreateEmptyDirectory(destination))
        return reject(L"owned source and destination folders unavailable");
    for (size_t index = 0u; index < kRootCount; ++index)
    {
        sources.push_back(sourceRoot / std::format(L"root-{}.bin", index));
        if (! WriteFilledTestFile(sources.back(), 4096u + index, static_cast<unsigned char>(0x40u + index)))
            return reject(L"source payload unavailable");
    }
    for (size_t index = firstBlocker; index <= lastBlocker; ++index)
    {
        if (! WriteFilledTestFile(destination / sources[index].filename(), 777u, 0xEEu))
            return reject(L"pre-existing destination blocker unavailable");
    }
    const auto hasBytes = [&](const std::filesystem::path& path, size_t bytes, unsigned char value) noexcept
    {
        std::string text;
        return ReadFileTextFsIo(io, path, text) && text == std::string(bytes, static_cast<char>(value));
    };
    const auto absent = [](const std::filesystem::path& path) noexcept
    {
        const DWORD attributes = GetFileAttributesW(path.c_str());
        const DWORD error      = attributes == INVALID_FILE_ATTRIBUTES ? GetLastError() : ERROR_SUCCESS;
        return attributes == INVALID_FILE_ATTRIBUTES && (error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND);
    };

    taskId = StartFileOperationAndGetId(operations,
                                        operation,
                                        FolderWindow::Pane::Left,
                                        FolderWindow::Pane::Right,
                                        state.fsLocal,
                                        sources,
                                        destination,
                                        FILESYSTEM_FLAG_NONE,
                                        false,
                                        0u,
                                        FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                        false,
                                        state.fsLocal);
    if (! taskId.has_value())
        return reject(L"actual per-item admission failed");

    // Copy only the completed prefix while locked; no live builder or Task borrow crosses a pump.
    std::array<std::optional<FileOperations::FileOperationItemResult>, kRootCount> completedBeforeCancel;
    std::optional<Task::ConflictPromptState> prompt;
    const auto held = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        auto* live = operations->FindTask(taskId.value());
        prompt     = TryGetConflictPromptCopy(live);
        if (! live || ! prompt.has_value())
            return false;
        std::scoped_lock lock(live->_sourceItemStatusMutex);
        if (live->_sourceItemResultBuilders.size() != kRootCount)
            return false;
        for (size_t index = 0u; index < kRootCount; ++index)
        {
            const auto& builder = live->_sourceItemResultBuilders[index];
            if (index < firstBlocker)
            {
                if (! builder.terminal.has_value() || builder.terminal->completion != FileOperations::ItemCompletion::Completed ||
                    builder.terminal->status != S_OK)
                    return false;
            }
            else
            {
                const auto expectedPhase = index <= lastBlocker ? Task::SourceItemExecutionPhase::MutationPossible : Task::SourceItemExecutionPhase::Preparing;
                if (builder.phase != expectedPhase || builder.terminal.has_value())
                    return false;
            }
        }
        for (size_t index = 0u; index < firstBlocker; ++index)
            completedBeforeCancel[index] = live->_sourceItemResultBuilders[index].terminal;
        return true;
    },
        {.timeout = SelfTest::Scale(std::chrono::seconds(15)), .operationName = L"per-item cancel first conflict prompt"});
    if (! held.conditionMet || ! prompt.has_value() || prompt->bucket != Task::ConflictBucket::RegularFileExists ||
        ! PromptHasAction(prompt.value(), Task::ConflictAction::Cancel) ||
        (prompt->destinationPath != (destination / sources[firstBlocker].filename()).native() &&
         prompt->destinationPath != (destination / sources[lastBlocker].filename()).native()))
        return reject(L"completed-prefix, occupied-worker and untouched-root witnesses did not precede the blocker prompt");
    AppendLog(std::format(L"Per-item cancel {} workers={}: before Cancel completed={} held={} preparing={}",
                          label,
                          concurrency,
                          firstBlocker,
                          concurrency,
                          kRootCount - lastBlocker - 1u));
    auto* task = operations->FindTask(taskId.value());
    if (! task || ! task->SubmitConflictDecision(prompt->generation, Task::ConflictAction::Cancel, false))
        return reject(L"the Cancel answer at the conflict prompt was rejected");
    task = nullptr; // Never retain a Task borrow across the next message pump.

    const auto quiet = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        if (auto* live = operations->FindTask(taskId.value()); live && TryGetConflictPromptCopy(live).has_value())
            live->RequestCancel();
        return state.completedTasks.contains(taskId.value()) && ! operations->FindTask(taskId.value()) && ! operations->HasActiveOperations();
    },
        {.timeout = SelfTest::Scale(std::chrono::seconds(30)), .operationName = L"per-item cancel completion quiet point"});
    const auto completion = state.completedTasks.find(taskId.value());
    if (! quiet.conditionMet || completion == state.completedTasks.end())
        return reject(L"the canceled task did not complete");
    const auto& info = completion->second;
    for (size_t index = 0u; index < info.sourceItemResults.size(); ++index)
    {
        const auto& item = info.sourceItemResults[index];
        AppendLog(std::format(L"Per-item cancel {} root={} pub/source/completion={}/{}/{} hr=0x{:08X}",
                              label,
                              index,
                              item ? static_cast<unsigned>(item->publication) : UINT_MAX,
                              item ? static_cast<unsigned>(item->sourceDisposition) : UINT_MAX,
                              item ? static_cast<unsigned>(item->completion) : UINT_MAX,
                              static_cast<unsigned long>(item ? item->status : E_PENDING)));
    }
    // Roots that finished before the cut make the canceled task partial, never indeterminate.
    const HRESULT expectedStatus = HRESULT_FROM_WIN32(firstBlocker > 0u ? ERROR_PARTIAL_COPY : ERROR_CANCELLED);
    if (info.hr != expectedStatus || info.configuredMaxConcurrency != concurrency || info.sourceItemResults.size() != kRootCount)
        return reject(std::format(L"task hr=0x{:08X} concurrency={} roots={}; expected 0x{:08X}, {} workers and {} roots",
                                  static_cast<unsigned long>(info.hr),
                                  info.configuredMaxConcurrency,
                                  info.sourceItemResults.size(),
                                  static_cast<unsigned long>(expectedStatus),
                                  concurrency,
                                  kRootCount));

    size_t untouchedCount = 0u;
    for (size_t index = 0u; index < kRootCount; ++index)
    {
        const auto& item           = info.sourceItemResults[index];
        const auto destinationLeaf = destination / sources[index].filename();
        const unsigned char value  = static_cast<unsigned char>(0x40u + index);
        if (! item.has_value())
            return reject(std::format(L"root {} has no terminal result", index));
        bool rootPassed = false;
        if (index < firstBlocker)
        {
            // Dispatched and finished: the root keeps its own receipt.
            const auto& before = completedBeforeCancel[index];
            rootPassed = before.has_value() && before->completion == item->completion && before->status == item->status &&
                         before->publication == item->publication && before->sourceDisposition == item->sourceDisposition &&
                         before->verification == item->verification && before->ownedStageDisposition == item->ownedStageDisposition &&
                         item->completion == FileOperations::ItemCompletion::Completed && item->publication == FileOperations::PublicationState::Published &&
                         item->sourceDisposition == (move ? FileOperations::SourceDisposition::Removed : FileOperations::SourceDisposition::Retained) &&
                         hasBytes(destinationLeaf, 4096u + index, value) && (move ? absent(sources[index]) : hasBytes(sources[index], 4096u + index, value));
        }
        else if (index <= lastBlocker)
        {
            // Held at (or behind) the prompt: canceled with known storage axes.
            rootPassed = item->completion == FileOperations::ItemCompletion::Canceled && item->publication != FileOperations::PublicationState::Unknown &&
                         item->publication != FileOperations::PublicationState::Published &&
                         item->sourceDisposition == FileOperations::SourceDisposition::Retained && hasBytes(destinationLeaf, 777u, 0xEEu) &&
                         hasBytes(sources[index], 4096u + index, value);
        }
        else
        {
            // Never dispatched: untouched, its source retained and no destination written.
            rootPassed = item->completion == FileOperations::ItemCompletion::Canceled && item->publication == FileOperations::PublicationState::NotAttempted &&
                         item->sourceDisposition == FileOperations::SourceDisposition::Retained && item->status == HRESULT_FROM_WIN32(ERROR_CANCELLED) &&
                         absent(destinationLeaf) && hasBytes(sources[index], 4096u + index, value);
            untouchedCount += rootPassed ? 1u : 0u;
        }
        if (! rootPassed)
            return reject(std::format(L"root {} result or storage contradicts its dispatch", index));
    }

    std::vector<Summary> summaries;
    operations->CollectCompletedTasks(summaries);
    const auto summary = std::ranges::find_if(summaries, [&](const Summary& candidate) noexcept { return candidate.taskId == taskId.value(); });
    if (summary == summaries.end())
        return reject(L"completed summary unavailable");
    const size_t retainedExpected = move ? kRootCount - firstBlocker : kRootCount;
    const bool retainedListed     = std::ranges::all_of(sources.begin() + static_cast<std::ptrdiff_t>(move ? firstBlocker : 0u),
                                                        sources.end(),
                                                        [&](const std::filesystem::path& source) noexcept
    { return std::ranges::find(summary->retainedSourcePaths, source) != summary->retainedSourcePaths.end(); });
    // A cancel after some roots finished names the cancel and its counts, never plain success.
    const std::wstring canceledSummary = firstBlocker > 0u
                                             ? FormatStringResource(nullptr,
                                                                    move ? IDS_FMT_FILEOPS_RESULT_CANCELED_MOVED : IDS_FMT_FILEOPS_RESULT_CANCELED_COPIED,
                                                                    static_cast<unsigned long>(firstBlocker),
                                                                    static_cast<unsigned long>(kRootCount - firstBlocker))
                                             : std::wstring{};
    if (summary->resultSummary != canceledSummary || summary->unknownPublicationItemCount != 0u || summary->unknownSourceCount != 0u ||
        summary->indeterminateItemCount != 0u || ! summary->unknownSourcePaths.empty() || summary->publishedItemCount != firstBlocker ||
        summary->removedSourceCount != (move ? firstBlocker : 0u) || summary->retainedSourceCount != retainedExpected || ! retainedListed ||
        summary->canceledRetainedSourceCount != kRootCount - firstBlocker || untouchedCount != kRootCount - lastBlocker - 1u)
        return reject(std::format(L"summary '{}' (expected '{}') unknownPublication={} unknownSource={} indeterminate={} published={} removed={} retained={} "
                                  L"canceledRetained={} listed={}",
                                  summary->resultSummary,
                                  canceledSummary,
                                  summary->unknownPublicationItemCount,
                                  summary->unknownSourceCount,
                                  summary->indeterminateItemCount,
                                  summary->publishedItemCount,
                                  summary->removedSourceCount,
                                  summary->retainedSourceCount,
                                  summary->canceledRetainedSourceCount,
                                  retainedListed));

    AppendLog(std::format(L"Per-item cancel {}: task={} workers={} finished={} held={} untouched={} summary='{}'",
                          label,
                          taskId.value(),
                          info.configuredMaxConcurrency,
                          firstBlocker,
                          concurrency,
                          untouchedCount,
                          summary->resultSummary));
    passed = true;
    return true;
}

// BUG-09: a same-binary component observation, not a transfer-authority bypass or throughput benchmark.
[[nodiscard]] SelfTest::SelfTestCaseResult RunFileOpsLocalAncestryMarkerProofCost(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept -> SelfTest::SelfTestCaseResult
    { return {.status = SelfTest::SelfTestCaseResult::Status::failed, .reason = std::wstring(reason)}; };
    if (! state.fileOps || ! state.fsLocal || ! Debug::Perf::HasJsonlOutput() || ! CancelOutstandingSelfTestOperations(state.fileOps))
        return reject(L"ancestry component owner, Local provider, JSONL sink or quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"ancestry component no-activation guard unavailable; ordinary runner desktop lease is still required");
    // Never fall through to the allocator's optional volume scan: this case requires the configured,
    // already marked alternate resource. The existing explicit runner opt-in remains independently required.
    const std::wstring configuredAlternate = GetEnvVarTrimmed(kAlternateTestRootEnvVar);
    if (configuredAlternate.empty())
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = L"BUG-09 paired cost needs the configured marked alternate root; no paired evidence"};
    std::wstring alternateReason;
    const auto alternateBase = TryCreateAlternateWritableVolumeSelfTestRoot(state.tempRoot, alternateReason);
    if (! alternateBase.has_value())
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(L"BUG-09 paired cost unavailable: {}; no paired evidence", alternateReason)};
    const auto primary      = state.tempRoot / L"ancestry-cost";
    const auto alternate    = alternateBase.value() / L"ancestry-cost";
    const auto cleanupRoots = [&]() noexcept
    {
        const bool primaryRemoved   = SelfTest::RemoveAll(primary);
        const bool alternateRemoved = SelfTest::RemoveAll(alternate);
        if (alternateRemoved)
        {
            // The allocator returns a shared case wrapper, not an RAII owner. Only remove
            // this exact acquired allocation when empty; never recurse into sibling data.
            const auto authorizedRoot = Common::Testing::GetDedicatedExternalTestSandboxBase(alternateBase.value(), Common::Testing::kTestSandboxDirectoryName);
            std::error_code cleanupError;
            if (! authorizedRoot.has_value() || ! Common::Testing::TestSandboxPathEquals(std::filesystem::path(configuredAlternate), authorizedRoot.value()) ||
                Common::Testing::TestSandboxPathEquals(alternateBase.value(), authorizedRoot.value()) ||
                ! Common::Testing::IsSameOrDescendantTestSandboxPath(alternateBase.value(), authorizedRoot.value()) ||
                ! Common::Testing::HasValidTestSandboxMarker(authorizedRoot.value()) ||
                ! Common::Testing::IsExistingTestSandboxPathReparseFree(alternateBase.value(), cleanupError) || cleanupError)
                return false;
            if (std::filesystem::is_empty(alternateBase.value(), cleanupError) && ! cleanupError)
                static_cast<void>(std::filesystem::remove(alternateBase.value(), cleanupError));
            if (cleanupError)
                return false;
            PruneEmptyAlternateVolumeSandboxParents(alternateBase.value());
        }
        return primaryRemoved && alternateRemoved;
    };
    bool rootsRemoved  = false;
    const auto cleanup = wil::scope_exit([&]() noexcept
    {
        if (! rootsRemoved && ! cleanupRoots())
            AppendLog(L"BUG-09 component cleanup failed; inspect the owned case roots");
    });
    if (! RecreateEmptyDirectory(primary) || ! RecreateEmptyDirectory(alternate))
        return reject(L"owned ancestry component roots unavailable");
    std::array<wchar_t, 64> primaryFs{};
    std::array<wchar_t, 64> alternateFs{};
    if (! GetVolumeInformationW(primary.root_path().c_str(), nullptr, 0u, nullptr, nullptr, nullptr, primaryFs.data(), static_cast<DWORD>(primaryFs.size())) ||
        ! GetVolumeInformationW(
            alternate.root_path().c_str(), nullptr, 0u, nullptr, nullptr, nullptr, alternateFs.data(), static_cast<DWORD>(alternateFs.size())))
        return reject(L"ancestry component filesystem provenance unavailable");
    Debug::Perf::Emit(
        L"FileOps.SelfTest.AncestryGateFilesystems", std::format(L"primary={};alternate={}", primaryFs.data(), alternateFs.data()), 0u, 0u, 0u, S_OK);
    wil::com_ptr<IFileSystemIO> io;
    if (! state.fsLocal.try_query_to(io.put()))
        return reject(L"Local IO unavailable for ancestry component witnesses");
    constexpr size_t kDirections     = 2u;
    constexpr size_t kIdentityModes  = 2u;
    constexpr size_t kShapes         = 4u;
    constexpr size_t kCallsPerWindow = 4u;
    // false=A observation-only identity guard; true=B the same guard plus real marker proof.
    constexpr std::array<std::array<bool, 4>, 6> kSchedule{{
        {{false, true, true, false}},
        {{true, false, false, true}},
        {{false, true, true, false}},
        {{true, false, false, true}},
        {{false, true, true, false}},
        {{true, false, false, true}},
    }};
    constexpr size_t kTimedGuards = kDirections * kIdentityModes * kShapes * kSchedule.size() * 4u * kCallsPerWindow;
    static_assert(kTimedGuards == 1536u);
    static_assert(kTimedGuards / 2u == 768u);
    constexpr std::array<std::wstring_view, kShapes> kShapeNames{L"shallow-existing", L"deep32-existing", L"deep32-missing8", L"deep32-extended"};
    const std::string bytes(4096u, 'a');
    uint64_t timedGuards   = 0u;
    uint64_t timedProofs   = 0u;
    uint64_t copyWitnesses = 0u;
    for (size_t direction = 0u; direction < kDirections; ++direction)
    {
        for (size_t identityMode = 0u; identityMode < kIdentityModes; ++identityMode)
        {
            for (size_t shape = 0u; shape < kShapes; ++shape)
            {
                const std::wstring cohort = std::format(L"d{}-i{}-{}", direction, identityMode, kShapeNames[shape]);
                auto sourceParent         = (direction == 0u ? primary : alternate) / cohort / L"src";
                auto destinationParent    = (direction == 0u ? alternate : primary) / cohort / L"dst";
                if (! RecreateEmptyDirectory(sourceParent) || ! RecreateEmptyDirectory(destinationParent))
                    return reject(L"ancestry cohort fixture creation failed");
                if (shape != 0u)
                {
                    for (size_t depth = 0u; depth < 32u; ++depth)
                    {
                        const auto component = std::format(L"level-{:02}-abcdefgh", depth);
                        sourceParent /= component;
                        // Leave exactly eight destination components missing in the missing-parent shape.
                        destinationParent /= component;
                        if (! RecreateEmptyDirectory(sourceParent) || ((shape != 2u || depth < 24u) && ! RecreateEmptyDirectory(destinationParent)))
                            return reject(L"deep ancestry cohort fixture creation failed");
                    }
                }
                const auto selected = sourceParent / L"selection";
                const auto target   = destinationParent / L"selection";
                if (! RecreateEmptyDirectory(selected) || ! WriteFileTextFsIo(io, selected / L"payload.bin", bytes))
                    return reject(L"ancestry cohort source unavailable");
                auto existingDestinationParent = destinationParent;
                if (shape == 2u)
                    for (size_t missing = 0u; missing < 8u; ++missing)
                        existingDestinationParent = existingDestinationParent.parent_path();
                const DWORD sourceAttributes      = GetFileAttributesW(Common::Paths::ToExtendedWin32Path(selected.native()).c_str());
                const DWORD destinationAttributes = GetFileAttributesW(Common::Paths::ToExtendedWin32Path(existingDestinationParent.native()).c_str());
                if (sourceAttributes == INVALID_FILE_ATTRIBUTES || destinationAttributes == INVALID_FILE_ATTRIBUTES ||
                    (sourceAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != FILE_ATTRIBUTE_DIRECTORY ||
                    (destinationAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != FILE_ATTRIBUTE_DIRECTORY)
                    return reject(L"ancestry component endpoints must be ordinary owned directories");
                FileOperations::QualifiedEndpoint sourceEndpoint{};
                FileOperations::QualifiedEndpoint destinationEndpoint{};
                if (! FileOperations::TryQualifyEndpointForSelfTest(
                        state.fsLocal, selected.native(), FILESYSTEM_COPY, L"builtin/file-system", L"host/default", sourceEndpoint) ||
                    ! FileOperations::TryQualifyEndpointForSelfTest(
                        state.fsLocal, existingDestinationParent.native(), FILESYSTEM_COPY, L"builtin/file-system", L"host/default", destinationEndpoint) ||
                    sourceEndpoint.rootId.empty() || destinationEndpoint.rootId.empty() || sourceEndpoint.rootId == destinationEndpoint.rootId ||
                    ! sourceEndpoint.pathIdentity.has_value() || ! destinationEndpoint.pathIdentity.has_value())
                    return reject(L"the two actual Local endpoints did not qualify as distinct roots");
                const std::wstring sourceText = shape == 3u ? Common::Paths::ToExtendedWin32Path(selected.native()) : selected.native();
                const std::wstring targetText = shape == 3u ? Common::Paths::ToExtendedWin32Path(target.native()) : target.native();
                if (shape != 0u && (selected.native().size() <= static_cast<size_t>(MAX_PATH) || target.native().size() <= static_cast<size_t>(MAX_PATH)))
                    return reject(L"deep ancestry fixture did not actually exceed MAX_PATH");
                // Existing test-only identity-less fixture wrapper; no production policy switch or new hook.
                RedSalamander::TestSupport::ScopedEnvironmentVariable identityTreatment(
                    kSelfTestEnvBindIdentityUnsupportedPath, identityMode == 1u ? std::optional<std::wstring_view>(selected.native()) : std::nullopt);
                Debug::Perf::Emit(L"FileOps.SelfTest.AncestryGateFixture", cohort, 0u, sourceText.size(), targetText.size(), S_OK);
                const auto observe = [&](bool withProof, bool timed, size_t block, size_t window, size_t iteration) noexcept
                {
                    const std::wstring detail =
                        std::format(L"{}-{}-b{}-w{}-n{}-{}", cohort, timed ? L"timed" : L"warm", block, window, iteration, withProof ? L"B" : L"A");
                    FileOperations::TransferSafetyState guardState{};
                    HRESULT guardStatus    = E_UNEXPECTED;
                    HRESULT proofStatus    = S_FALSE;
                    bool sourceBound       = false;
                    bool sourceIsDirectory = false;
                    bool inside            = false;
                    const auto sinkBefore  = Debug::Perf::GetJsonlDebugSnapshotForSelfTest();
                    const auto started     = std::chrono::steady_clock::now();
                    {
                        auto guard        = FileOperations::PrepareTransferMutationGuard(state.fsLocal.get(),
                                                                                         state.fsLocal.get(),
                                                                                         sourceEndpoint,
                                                                                         destinationEndpoint,
                                                                                         FileOperations::TransferIntent::Copy,
                                                                                         sourceText,
                                                                                         targetText);
                        guardState        = guard.state;
                        guardStatus       = guard.status;
                        sourceBound       = static_cast<bool>(guard.source.boundObject);
                        sourceIsDirectory = guard.source.kind == FILESYSTEM_BOUND_DIRECTORY;
                        if (withProof &&
                            (guardState == FileOperations::TransferSafetyState::Ready || guardState == FileOperations::TransferSafetyState::Unsupported))
                        {
                            const auto proof = FileOperations::ProbeLocalDirectoryTransferAncestry(
                                sourceText, targetText, destinationEndpoint.pathIdentity.value(), []() noexcept { return false; });
                            proofStatus = proof.status;
                            inside      = proof.destinationInsideSource;
                        }
                        // A stops here: no ExecuteOperation, result publication or transfer authority.
                        // Both paths release the same guard bindings inside the measured lifetime.
                    }
                    const uint64_t elapsed  = Debug::Perf::ElapsedUs(started);
                    const auto sinkAfter    = Debug::Perf::GetJsonlDebugSnapshotForSelfTest();
                    const bool correctGuard = identityMode == 0u ? guardState == FileOperations::TransferSafetyState::Ready && sourceBound && sourceIsDirectory
                                                                 : guardState == FileOperations::TransferSafetyState::Unsupported && ! sourceBound;
                    const bool correct      = correctGuard && (! withProof || (proofStatus == S_OK && ! inside));
                    Debug::Perf::EmitDurationUs(L"FileOps.SelfTest.AncestryGateCallUs",
                                                detail,
                                                elapsed,
                                                static_cast<uint64_t>(guardState),
                                                withProof ? 1u : 0u,
                                                correct ? S_OK : E_FAIL);
                    Debug::Perf::EmitDurationUs(L"FileOps.SelfTest.AncestryGateJsonlUs",
                                                detail,
                                                sinkAfter.threadWriteElapsedUs - sinkBefore.threadWriteElapsedUs,
                                                sinkAfter.threadWriteCalls - sinkBefore.threadWriteCalls,
                                                0u,
                                                S_OK);
                    Debug::Perf::Emit(
                        L"FileOps.SelfTest.AncestryGateGuardStatus", detail, 0u, static_cast<uint64_t>(guardState), sourceBound ? 1u : 0u, guardStatus);
                    if (timed)
                    {
                        ++timedGuards;
                        if (withProof &&
                            (guardState == FileOperations::TransferSafetyState::Ready || guardState == FileOperations::TransferSafetyState::Unsupported))
                            ++timedProofs;
                    }
                    return correct;
                };
                std::vector<PerfMetricSample> proofBefore;
                std::vector<PerfMetricSample> injectedBefore;
                if (! TryReadPerfMetricSamples("FileOps.Transfer.InsideSourceProbeUs", proofBefore) ||
                    ! TryReadPerfMetricSamples("FileOps.Local.BindIdentityUnsupportedInjected", injectedBefore))
                    return reject(L"ancestry component metric admission failed");
                if (! observe(false, false, 0u, 0u, 0u) || ! observe(true, false, 0u, 1u, 0u))
                    return reject(L"ancestry component warmup did not establish its expected guard/proof treatment");
                for (size_t block = 0u; block < kSchedule.size(); ++block)
                    for (size_t window = 0u; window < kSchedule[block].size(); ++window)
                        for (size_t iteration = 0u; iteration < kCallsPerWindow; ++iteration)
                            if (! observe(kSchedule[block][window], true, block, window, iteration))
                                return reject(L"ancestry component treatment changed guard state or outside-proof outcome");
                std::vector<PerfMetricSample> proofAfter;
                std::vector<PerfMetricSample> injectedAfter;
                constexpr size_t kProofsPerCohortWithWarmup = 1u + kSchedule.size() * 2u * kCallsPerWindow;
                constexpr size_t kGuardsPerCohortWithWarmup = 2u + kSchedule.size() * 4u * kCallsPerWindow;
                if (! TryReadPerfMetricSamples("FileOps.Transfer.InsideSourceProbeUs", proofAfter) ||
                    proofAfter.size() != proofBefore.size() + kProofsPerCohortWithWarmup ||
                    ! TryReadPerfMetricSamples("FileOps.Local.BindIdentityUnsupportedInjected", injectedAfter) ||
                    injectedAfter.size() != injectedBefore.size() + (identityMode == 1u ? kGuardsPerCohortWithWarmup : 0u))
                    return reject(L"actual marker-proof or legitimate identity-less injection counts differ from the fixed treatment");
                for (size_t row = proofBefore.size(); row < proofAfter.size(); ++row)
                {
                    const auto& sample          = proofAfter[row];
                    const uint64_t fixedLookups = shape == 2u ? 13u : 5u;
                    if (sample.hr != S_OK || sample.value1 == 0u || sample.value1 > 1024u || sample.value0 != sample.value1 + fixedLookups)
                        return reject(L"outside-marker status, candidate-probe or attribute-lookup accounting changed");
                }
                // The missing8 shape measures the full missing-parent chain above. A real Copy
                // requires its selected destination folder to exist, so materialize only that
                // owned parent chain after every measured guard/proof assertion has completed.
                // The final selected leaf stays absent and the untimed witness uses the same path.
                if (shape == 2u && ! SelfTest::EnsureDirectory(destinationParent))
                    return reject(std::format(L"missing8 Copy witness could not materialize its owned destination parents: cohort={} pathLength={}",
                                              cohort,
                                              destinationParent.native().size()));

                const std::wstring copyDestinationParentText =
                    shape == 3u ? Common::Paths::ToExtendedWin32Path(destinationParent.native()) : destinationParent.native();
                FileOperations::QualifiedEndpoint copyDestinationEndpoint = destinationEndpoint;
                if (shape == 2u && (! FileOperations::TryQualifyEndpointForSelfTest(state.fsLocal,
                                                                                    Common::Paths::ToExtendedWin32Path(destinationParent.native()),
                                                                                    FILESYSTEM_COPY,
                                                                                    L"builtin/file-system",
                                                                                    L"host/default",
                                                                                    copyDestinationEndpoint) ||
                                    copyDestinationEndpoint.rootId.empty() || ! copyDestinationEndpoint.pathIdentity.has_value() ||
                                    ! FileOperations::QualifiedEndpointsReferToSameRoot(destinationEndpoint, copyDestinationEndpoint) ||
                                    FileOperations::QualifiedEndpointsReferToSameRoot(sourceEndpoint, copyDestinationEndpoint)))
                    return reject(std::format(L"missing8 actual Copy parent did not qualify on the cohort destination root: cohort={} pathLength={}",
                                              cohort,
                                              destinationParent.native().size()));

                unsigned long finalTargetAttributes = 0u;
                const std::wstring finalTargetText  = Common::Paths::ToExtendedWin32Path(target.native());
                const HRESULT finalTargetHr         = io->GetAttributes(finalTargetText.c_str(), &finalTargetAttributes);
                if (finalTargetHr != HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND))
                    return reject(std::format(L"untimed Copy witness final leaf must be absent under its qualified parent: cohort={} hr=0x{:08X} pathLength={}",
                                              cohort,
                                              static_cast<unsigned long>(finalTargetHr),
                                              target.native().size()));

                // Untimed actual task routing witness, only after both observation treatments have finished.
                // No baseline observation is passed to this task: it must run its own production gate.
                using State = FolderWindow::FileOperationState;
                FileOperations::TransferPlan plan{};
                plan.intent                         = FileOperations::TransferIntent::Copy;
                plan.strategy                       = FileOperations::OperationStrategy::Copy;
                plan.sourceEndpoint                 = sourceEndpoint;
                plan.destinationEndpoint            = copyDestinationEndpoint;
                plan.selectedItems                  = {{.providerPath = sourceText}};
                plan.destination.providerFolderPath = copyDestinationParentText;
                State::Task task(*state.fileOps);
                task._operation                = FILESYSTEM_COPY;
                task._executionMode            = State::ExecutionMode::PerItem;
                task._fileSystem               = state.fsLocal;
                task._sourcePaths              = {std::filesystem::path(sourceText)};
                task._sourcePluginId           = sourceEndpoint.pluginId;
                task._sourcePluginShortId      = L"file";
                task._sourceInstanceContext    = sourceEndpoint.instanceId;
                task._sourcePathAttributesHint = {FILE_ATTRIBUTE_DIRECTORY};
                task.InitializeAdmissionInputs(std::make_shared<const FileOperations::FileOperationPlanGroup>(
                                                   FileOperations::FileOperationPlanGroup{FileOperations::FileOperationPlan{std::move(plan)}}),
                                               {.fileSystem      = state.fsLocal,
                                                .folder          = destinationParent,
                                                .pluginId        = copyDestinationEndpoint.pluginId,
                                                .pluginShortId   = L"file",
                                                .instanceContext = copyDestinationEndpoint.instanceId});
                task.InitializeSourceItemResultBuilders();
                const auto diagnosticCleanup = wil::scope_exit([&]() noexcept { state.fileOps->DebugRemoveDiagnosticsForTask(task._taskId); });
                const HRESULT prepared       = task.PrepareMutationInterlockScopes();
                const HRESULT copied         = FAILED(prepared) ? prepared : task.ExecuteOperation();
                std::string sourceBytes;
                std::string copiedBytes;
                const bool sourceRead         = ReadFileTextFsIo(io, selected / L"payload.bin", sourceBytes);
                const bool destinationRead    = ReadFileTextFsIo(io, target / L"payload.bin", copiedBytes);
                const bool sourceBytesMatch   = sourceRead && sourceBytes == bytes;
                const bool destinationMatches = destinationRead && copiedBytes == bytes;
                if (copied != S_OK || ! sourceBytesMatch || ! destinationMatches)
                    return reject(std::format(L"untimed actual Copy witness failed: cohort={} prepared=0x{:08X} copied=0x{:08X} sourceRead={} "
                                              L"sourceBytesMatch={} destinationRead={} destinationBytesMatch={} sourcePathLength={} targetPathLength={}",
                                              cohort,
                                              static_cast<unsigned long>(prepared),
                                              static_cast<unsigned long>(copied),
                                              sourceRead,
                                              sourceBytesMatch,
                                              destinationRead,
                                              destinationMatches,
                                              selected.native().size(),
                                              target.native().size()));
                std::vector<PerfMetricSample> witnessProof;
                if (! TryReadPerfMetricSamples("FileOps.Transfer.InsideSourceProbeUs", witnessProof) || witnessProof.size() <= proofAfter.size())
                    return reject(L"untimed Copy did not actually traverse the production marker-proof gate");
                for (size_t row = proofAfter.size(); row < witnessProof.size(); ++row)
                    if (witnessProof[row].hr != S_OK || witnessProof[row].value1 == 0u)
                        return reject(L"untimed Copy marker-proof routing witness failed");
                std::wstring cleanupFailure;
                const auto verifyMarkerCleanup = [&](const std::filesystem::path& parent, std::wstring_view role) noexcept
                {
                    std::error_code listError;
                    const std::filesystem::path cleanupParent(Common::Paths::ToExtendedWin32Path(parent.native()));
                    for (std::filesystem::directory_iterator entry(cleanupParent, listError), end; ! listError && entry != end; entry.increment(listError))
                    {
                        if (entry->path().filename().native().starts_with(L"inside-source-check."))
                        {
                            cleanupFailure = std::format(
                                L"ancestry marker survived its owned handle lifetime: cohort={} parent={} pathLength={}", cohort, role, parent.native().size());
                            return false;
                        }
                    }
                    if (listError)
                    {
                        cleanupFailure = std::format(L"ancestry control-parent cleanup observation failed: cohort={} parent={} error={} pathLength={}",
                                                     cohort,
                                                     role,
                                                     listError.value(),
                                                     parent.native().size());
                        return false;
                    }
                    return true;
                };
                if (! verifyMarkerCleanup(existingDestinationParent, L"original-nearest-ancestor") ||
                    (destinationParent != existingDestinationParent && ! verifyMarkerCleanup(destinationParent, L"materialized-copy-parent")))
                    return reject(cleanupFailure);
                ++copyWitnesses;
                Debug::Perf::Emit(L"FileOps.SelfTest.AncestryGateCopyWitness", cohort, 0u, 1u, 0u, copied);
            }
        }
    }
    const bool complete = timedGuards == kTimedGuards && timedProofs == kTimedGuards / 2u && copyWitnesses == 16u;
    Debug::Perf::Emit(L"FileOps.SelfTest.AncestryGateTotals",
                      L"six-ABBA-BAAB-blocks;four-calls-per-window;warm-and-witness-excluded",
                      0u,
                      timedGuards,
                      timedProofs,
                      complete ? S_OK : E_FAIL);
    rootsRemoved = cleanupRoots();
    if (! rootsRemoved)
        return reject(L"ancestry component root cleanup failed");
    return complete ? SelfTest::SelfTestCaseResult{.status = SelfTest::SelfTestCaseResult::Status::passed}
                    : reject(L"ancestry component sample/witness counts incomplete");
}
