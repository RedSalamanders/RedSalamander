#include "FileSystemMtp.h"

#include <algorithm>
#include <chrono>
#include <cstring>
#include <deque>
#include <format>
#include <limits>
#include <mutex>
#include <new>
#include <stop_token>
#include <system_error>
#include <unordered_map>
#include <unordered_set>
#include <utility>

#pragma warning(push)
// (C6297) Arithmetic overflow. Results might not be an expected value.
// (C28182) Dereferencing NULL pointer.
#pragma warning(disable : 6297 28182)
#include <yyjson.h>
#pragma warning(pop)

#include "DeleteOnCloseTemporaryFile.h"
#include "FileSystemMtpResources.h"
#include "HandleIo.h"
#include "Helpers.h"
#include "LocalFileTransaction.h"
#include "YyjsonHelpers.h"

extern HINSTANCE g_hInstance;

using namespace FileSystemMtpInternal;

namespace
{
static const int kFileSystemMtpModuleAnchor = 0;

[[nodiscard]] const wchar_t* LocalizedPluginName() noexcept
{
    static const std::wstring name = LoadEmbeddedStringResource(g_hInstance, IDS_FILESYSTEMMTP_NAME);
    return name.c_str();
}

[[nodiscard]] const wchar_t* LocalizedPluginDescription() noexcept
{
    static const std::wstring description = LoadStringResource(g_hInstance, IDS_FILESYSTEMMTP_DESCRIPTION);
    return description.c_str();
}

[[nodiscard]] const wchar_t* LocalizedFileSystemName() noexcept
{
    static const std::wstring name = LoadEmbeddedStringResource(g_hInstance, IDS_FILESYSTEMMTP_FSNAME);
    return name.c_str();
}

[[nodiscard]] const char* BoolText(bool value) noexcept
{
    return value ? "true" : "false";
}

struct OverwriteJournalContext
{
    bool failWrites      = false;
    bool mutatingCommand = false;
    std::wstring deviceIdentity;
};

struct OverwriteJournalToken
{
    std::wstring path;
    std::wstring deviceIdentity;
    uint64_t cacheGeneration = 0u;
    bool recorded            = false;
};

struct OverwriteJournalEntry
{
    uint32_t schemaVersion = 0u;
    std::string phase;
    std::wstring deviceIdentity;
    std::wstring sourcePath;
    std::wstring destinationPath;
    std::wstring tempPath;
    bool hasDeclaredSizeBytes           = false;
    uint64_t declaredSizeBytes          = 0;
    bool hasJournalTimestampFileTimeUtc = false;
    __int64 journalTimestampFileTimeUtc = 0;
    std::string sourceTransmitHashHex;
    std::wstring tempPuid;
    std::wstring destinationPuid;
    uint32_t replayAttemptCount = 0;
};

constexpr uint32_t kOverwriteJournalRetainedReplayLimit = 3u;

struct OverwriteJournalCacheState
{
    uint64_t generation = 0u;
    bool absent         = false;
};

std::mutex g_overwriteJournalAbsentMutex;
std::unordered_map<std::wstring, OverwriteJournalCacheState> g_overwriteJournalCacheStates;
std::mutex g_activeJournalDevicesMutex;
std::unordered_set<std::wstring> g_activeJournalDevices;
thread_local std::stop_token g_currentBackendSession;

[[nodiscard]] HRESULT CheckBackendSession() noexcept
{
    return g_currentBackendSession.stop_requested() ? HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED) : S_OK;
}
#if defined(ENABLE_TESTS)
std::atomic_uint64_t g_overwriteJournalFilesystemProbes{0};
#endif

[[nodiscard]] std::string HashHex(uint64_t value);
[[nodiscard]] std::wstring OverwriteJournalDeviceIdentity(std::wstring_view connectionDevicePuid,
                                                          std::wstring_view connectionHost,
                                                          std::wstring_view normalizedPath);
[[nodiscard]] HRESULT GetOverwriteJournalPath(const OverwriteJournalContext& context, std::wstring& path) noexcept;
[[nodiscard]] HRESULT RecordOverwriteJournalIntent(const OverwriteJournalContext& context,
                                                   std::wstring_view sourcePath,
                                                   std::wstring_view destinationPath,
                                                   std::wstring_view tempPath,
                                                   uint64_t declaredSizeBytes,
                                                   std::string_view sourceTransmitHashHex,
                                                   OverwriteJournalToken& token) noexcept;
[[nodiscard]] HRESULT RecordOverwriteJournalTempIdentity(const OverwriteJournalContext& context,
                                                         std::wstring_view sourcePath,
                                                         std::wstring_view destinationPath,
                                                         std::wstring_view tempPath,
                                                         uint64_t declaredSizeBytes,
                                                         std::string_view sourceTransmitHashHex,
                                                         std::wstring_view tempPuid,
                                                         std::wstring_view destinationPuid,
                                                         OverwriteJournalToken& token) noexcept;
void ClearOverwriteJournalIntent(OverwriteJournalToken& token) noexcept;
[[nodiscard]] HRESULT ReplayOverwriteJournal(IMtpBackend& backend, const OverwriteJournalContext& context) noexcept;

HRESULT PrepareDeviceSourceOverwriteVerify(IMtpBackend& backend,
                                           std::wstring_view sourcePath,
                                           std::string_view verifyLevel,
                                           std::optional<std::vector<std::byte>>& sourceBytes) noexcept
{
    sourceBytes.reset();
    if (verifyLevel != "deviceReread")
    {
        return S_OK;
    }

    unsigned long sourceAttributes = 0;
    HRESULT hr                     = backend.GetAttributes(sourcePath, sourceAttributes);
    if (FAILED(hr))
    {
        return hr;
    }

    if ((sourceAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0)
    {
        return S_OK;
    }

    std::vector<std::byte> bytes;
    hr = backend.ReadFile(sourcePath, bytes);
    if (FAILED(hr))
    {
        return hr;
    }

    Debug::Perf::EmitValue(L"mtp.verify.device_source_bytes", static_cast<uint64_t>(bytes.size()), S_OK);
    sourceBytes = std::move(bytes);
    return S_OK;
}

HRESULT VerifyDeviceSourceOverwrite(IMtpBackend& backend,
                                    std::wstring_view destinationPath,
                                    std::string_view verifyLevel,
                                    const std::optional<std::vector<std::byte>>& sourceBytes) noexcept
{
    if (verifyLevel == "deviceReread" && sourceBytes.has_value())
    {
        std::vector<std::byte> reread;
        HRESULT hr = backend.ReadFile(destinationPath, reread);
        if (FAILED(hr))
        {
            return hr;
        }

        Debug::Perf::EmitValue(L"mtp.verify.device_source_reread_bytes", static_cast<uint64_t>(reread.size()), S_OK);
        const std::vector<std::byte>& expected = sourceBytes.value();
        if (reread.size() != expected.size() || ! std::equal(reread.begin(), reread.end(), expected.begin(), expected.end()))
        {
            Debug::Perf::EmitValue(L"mtp.verify.mismatch", 1u, HRESULT_FROM_WIN32(ERROR_CRC));
            return HRESULT_FROM_WIN32(ERROR_CRC);
        }

        return S_OK;
    }

    Debug::Perf::EmitValue(L"mtp.verify.device_source_trust_commit", 1u, S_OK);
    return S_OK;
}

HRESULT VerifyCommittedOverwrite(IMtpBackend& backend,
                                 std::wstring_view normalizedPath,
                                 std::string_view verifyLevel,
                                 HANDLE stagingFile,
                                 uint64_t sizeBytes,
                                 uint64_t transmitHash) noexcept
{
    uint64_t committedSize = 0;
    HRESULT hr             = backend.GetFileSize(normalizedPath, committedSize);
    if (FAILED(hr))
    {
        return hr;
    }

    Debug::Perf::EmitValue(L"mtp.verify.size_bytes", committedSize, S_OK);
    if (committedSize != sizeBytes)
    {
        Debug::Perf::EmitValue(L"mtp.verify.mismatch", 1u, HRESULT_FROM_WIN32(ERROR_CRC));
        return HRESULT_FROM_WIN32(ERROR_CRC);
    }

    if (verifyLevel == "deviceReread")
    {
        hr = backend.CompareFileWithHandle(normalizedPath, stagingFile, sizeBytes);
        Debug::Perf::EmitValue(L"mtp.verify.device_reread_bytes", sizeBytes, hr);
        if (FAILED(hr))
        {
            Debug::Perf::EmitValue(L"mtp.verify.mismatch", 1u, HRESULT_FROM_WIN32(ERROR_CRC));
            return hr;
        }

        return S_OK;
    }

    if (verifyLevel == "sizeOnly")
    {
        Debug::Perf::EmitValue(L"mtp.verify.size_only", committedSize, S_OK);
        return S_OK;
    }

    Debug::Perf::EmitValue(L"mtp.verify.transmit_hash", transmitHash, S_OK);
    return S_OK;
}

[[nodiscard]] HRESULT MakeWriterTempPath(std::wstring_view normalizedPath, std::wstring_view infix, std::wstring& tempPath) noexcept
{
    const std::wstring normalized = NormalizeMtpPath(normalizedPath);
    if (normalized == L"/")
    {
        return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    }

    const std::wstring parent         = ParentPath(normalized);
    const std::wstring leaf           = LeafName(normalized);
    const std::wstring readablePrefix = std::wstring(L".") + leaf;
    std::wstring tempLeaf;
    const HRESULT hr = Common::Paths::BuildUniqueSiblingName(std::wstring_view(readablePrefix), infix, std::wstring_view(L".tmp"), 255u, tempLeaf);
    if (FAILED(hr))
    {
        return hr;
    }

    tempPath = FileSystemMtpInternal::JoinPath(parent, tempLeaf);
    return S_OK;
}

[[nodiscard]] HRESULT MakeOverwriteTempPath(std::wstring_view normalizedPath, std::wstring& tempPath) noexcept
{
    return MakeWriterTempPath(normalizedPath, L".rs-mtp-overwrite-", tempPath);
}

// New files upload directly to the final name. The provider uses an exclusive create; a failed
// upload can leave partial bytes, so the host treats non-conflict failures as unknown publication.
[[nodiscard]] HRESULT CommitWriterCreateDirect(IMtpBackend& backend, std::wstring_view normalizedPath, HANDLE stagingFile, uint64_t sizeBytes) noexcept
{
    LARGE_INTEGER origin{};
    if (SetFilePointerEx(stagingFile, origin, nullptr, FILE_BEGIN) == FALSE)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }
    const HRESULT hr = backend.WriteFileFromHandle(normalizedPath, stagingFile, sizeBytes, false);
    Debug::Perf::EmitValue(L"mtp.create.direct_upload", 1u, hr);
    return hr;
}

[[nodiscard]] HRESULT ReadPersistentIdFromItemProperties(IMtpBackend& backend, std::wstring_view path, std::wstring& persistentId) noexcept
{
    persistentId.clear();

    std::string jsonUtf8;
    HRESULT hr = backend.GetItemProperties(path, jsonUtf8);
    if (FAILED(hr))
    {
        return hr;
    }

    std::string jsonCopy(jsonUtf8);
    yyjson_doc* doc = yyjson_read_opts(jsonCopy.data(), jsonCopy.size(), YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM, nullptr, nullptr);
    if (! doc)
    {
        return E_FAIL;
    }
    auto freeDoc = wil::scope_exit([&]() noexcept { yyjson_doc_free(doc); });

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return E_FAIL;
    }

    yyjson_val* persistentIdValue = yyjson_obj_get(root, "persistentId");
    if (! persistentIdValue || ! yyjson_is_str(persistentIdValue))
    {
        return E_FAIL;
    }

    const char* persistentIdUtf8 = yyjson_get_str(persistentIdValue);
    if (! persistentIdUtf8 || persistentIdUtf8[0] == '\0')
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    persistentId = Utf16FromUtf8(persistentIdUtf8);
    if (persistentId.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    return S_OK;
}

// C9: the replaced object is the one the user decided on. `decidedPersistentId` is the identity the
// writer resolved when the host handed it the occupant it showed (empty for callers that never did:
// the decision is then the start of this commit). The live occupant is resolved once more here,
// before any byte reaches the device; a different one refuses the commit with ERROR_REVISION_MISMATCH.
[[nodiscard]] HRESULT ResolveDecidedDestinationPersistentId(IMtpBackend& backend,
                                                            std::wstring_view normalizedPath,
                                                            std::wstring_view decidedPersistentId,
                                                            std::wstring& destinationPersistentId) noexcept
{
    std::wstring livePersistentId;
    const HRESULT hr = ReadPersistentIdFromItemProperties(backend, normalizedPath, livePersistentId);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.destination_puid_missing", 1u, hr);
        return hr;
    }
    if (! decidedPersistentId.empty() && livePersistentId != decidedPersistentId)
    {
        constexpr HRESULT mismatchHr = HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        Debug::Perf::EmitValue(L"mtp.overwrite.decided_occupant_replaced", 1u, mismatchHr);
        return mismatchHr;
    }
    destinationPersistentId = std::move(livePersistentId);
    return S_OK;
}

[[nodiscard]] HRESULT PublishVerifiedOverwriteTemp(IMtpBackend& backend,
                                                   std::wstring_view tempPath,
                                                   std::wstring_view destinationPath,
                                                   std::wstring_view tempPersistentId) noexcept
{
    RETURN_IF_FAILED(CheckBackendSession());
    RETURN_IF_FAILED(backend.RenameItem(tempPath, destinationPath, false, tempPersistentId));
    RETURN_IF_FAILED(CheckBackendSession());

    const std::wstring parent = ParentPath(destinationPath);
    std::vector<MtpItem> items;
    RETURN_IF_FAILED(backend.EnumerateDirectory(parent, items));
    RETURN_IF_FAILED(CheckBackendSession());
    bool foundPublishedTemp = false;
    for (const MtpItem& item : items)
    {
        if (FileSystemMtpInternal::JoinPath(parent, item.name) != destinationPath)
            continue;
        if (foundPublishedTemp || item.persistentId != tempPersistentId)
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        foundPublishedTemp = true;
    }
    return foundPublishedTemp ? S_OK : HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
}

HRESULT CommitWriterOverwriteWithTempSwap(IMtpBackend& backend,
                                          std::wstring_view normalizedPath,
                                          std::wstring_view decidedDestinationPersistentId,
                                          HANDLE stagingFile,
                                          uint64_t sizeBytes,
                                          uint64_t transmitHash,
                                          std::string_view verifyLevel,
                                          const OverwriteJournalContext& journalContext,
                                          const std::shared_ptr<std::atomic_bool>& tempPuidMissing,
                                          const std::shared_ptr<std::atomic_bool>& tempPuidPresent) noexcept
{
    std::wstring tempPath;
    HRESULT hr = MakeOverwriteTempPath(normalizedPath, tempPath);
    if (FAILED(hr))
    {
        return hr;
    }

    // C9: resolve the decided occupant before the upload; the identity-matched delete below refuses
    // one that changes while the temp is uploading.
    std::wstring destinationPersistentId;
    hr = ResolveDecidedDestinationPersistentId(backend, normalizedPath, decidedDestinationPersistentId, destinationPersistentId);
    if (FAILED(hr))
    {
        return hr;
    }

    OverwriteJournalToken journalToken;
    hr = RecordOverwriteJournalIntent(journalContext, L"", normalizedPath, tempPath, sizeBytes, HashHex(transmitHash), journalToken);
    if (FAILED(hr))
    {
        return hr;
    }

    bool clearJournal       = true;
    auto clearJournalOnExit = wil::scope_exit([&]() noexcept
    {
        if (clearJournal && SUCCEEDED(CheckBackendSession()))
        {
            ClearOverwriteJournalIntent(journalToken);
        }
    });

    RETURN_IF_FAILED(CheckBackendSession());
    hr = backend.WriteFileFromHandle(tempPath, stagingFile, sizeBytes, false);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.temp_upload_failed", 1u, hr);
        return hr;
    }

    bool cleanupTemp = true;
    auto cleanup     = wil::scope_exit([&]() noexcept
    {
        if (cleanupTemp && SUCCEEDED(CheckBackendSession()))
        {
            static_cast<void>(backend.DeleteItem(tempPath, false));
        }
    });

    hr = VerifyCommittedOverwrite(backend, tempPath, verifyLevel, stagingFile, sizeBytes, transmitHash);
    if (FAILED(hr))
    {
        return hr;
    }

    std::wstring tempPersistentId;
    hr = ReadPersistentIdFromItemProperties(backend, tempPath, tempPersistentId);
    if (FAILED(hr))
    {
        if (tempPuidMissing)
        {
            tempPuidMissing->store(true, std::memory_order_release);
        }
        Debug::Perf::EmitValue(L"mtp.overwrite.temp_puid_missing", 1u, hr);
        return hr;
    }
    if (tempPuidPresent)
    {
        tempPuidPresent->store(true, std::memory_order_release);
    }
    Debug::Perf::EmitValue(L"mtp.overwrite.temp_puid_present", 1u, S_OK);

    hr = RecordOverwriteJournalTempIdentity(
        journalContext, L"", normalizedPath, tempPath, sizeBytes, HashHex(transmitHash), tempPersistentId, destinationPersistentId, journalToken);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_write_failed", 1u, hr);
        return hr;
    }

    cleanupTemp  = false;
    clearJournal = false;
    // R0c-OR3: the replaced object is deleted only when its live identity is the journaled one; a
    // different occupant at that name (a concurrent writer) refuses the commit with
    // ERROR_REVISION_MISMATCH and nothing is deleted.
    RETURN_IF_FAILED(CheckBackendSession());
    hr = backend.DeleteItemByIdentity(normalizedPath, destinationPersistentId, false);
    if (FAILED(hr))
    {
        // R0c-OR2: the verified temp and its identified journal entry survive. The device may have
        // removed the original despite the reported failure; replay resolves the pair from live PUID
        // state (temp removed beside an intact original, committed when the original is gone).
        Debug::Perf::EmitValue(L"mtp.overwrite.delete_original_failed", 1u, hr);
        return hr;
    }

    hr = PublishVerifiedOverwriteTemp(backend, tempPath, normalizedPath, tempPersistentId);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.rename_temp_failed", 1u, hr);
        return hr;
    }

    clearJournal = true;
    Debug::Perf::EmitValue(L"mtp.overwrite.temp_swap_committed", 1u, S_OK);
    return S_OK;
}

HRESULT CommitDeviceSourceOverwriteWithTempSwap(IMtpBackend& backend,
                                                std::wstring_view sourcePath,
                                                std::wstring_view destinationPath,
                                                bool moveSource,
                                                std::string_view verifyLevel,
                                                const OverwriteJournalContext& journalContext,
                                                const std::shared_ptr<std::atomic_bool>& tempPuidMissing,
                                                const std::shared_ptr<std::atomic_bool>& tempPuidPresent) noexcept
{
    std::wstring tempPath;
    HRESULT hr = MakeOverwriteTempPath(destinationPath, tempPath);
    if (FAILED(hr))
    {
        return hr;
    }

    // C9: the decision for a device-source overwrite is the start of the operation; resolve the
    // occupant now, before the temp copy, and delete only that identity later.
    std::wstring destinationPersistentId;
    hr = ResolveDecidedDestinationPersistentId(backend, destinationPath, std::wstring_view{}, destinationPersistentId);
    if (FAILED(hr))
    {
        return hr;
    }

    std::wstring sourcePersistentId;
    if (moveSource)
    {
        backend.RefreshPathOccupancy(sourcePath);
        RETURN_IF_FAILED(ReadPersistentIdFromItemProperties(backend, sourcePath, sourcePersistentId));
    }

    OverwriteJournalToken journalToken;
    hr = RecordOverwriteJournalIntent(journalContext, sourcePath, destinationPath, tempPath, 0u, "device-source", journalToken);
    if (FAILED(hr))
    {
        return hr;
    }

    bool clearJournal       = true;
    auto clearJournalOnExit = wil::scope_exit([&]() noexcept
    {
        if (clearJournal && SUCCEEDED(CheckBackendSession()))
        {
            ClearOverwriteJournalIntent(journalToken);
        }
    });

    std::optional<std::vector<std::byte>> sourceVerifyBytes;
    hr = PrepareDeviceSourceOverwriteVerify(backend, sourcePath, verifyLevel, sourceVerifyBytes);
    if (FAILED(hr))
    {
        return hr;
    }

    RETURN_IF_FAILED(CheckBackendSession());
    hr = backend.CopyItem(sourcePath, tempPath, false, sourcePersistentId);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.temp_copy_failed", 1u, hr);
        return hr;
    }

    bool cleanupTemp = true;
    auto cleanup     = wil::scope_exit([&]() noexcept
    {
        if (cleanupTemp && SUCCEEDED(CheckBackendSession()))
        {
            static_cast<void>(backend.DeleteItem(tempPath, true));
        }
    });

    hr = VerifyDeviceSourceOverwrite(backend, tempPath, verifyLevel, sourceVerifyBytes);
    if (FAILED(hr))
    {
        return hr;
    }

    std::wstring tempPersistentId;
    hr = ReadPersistentIdFromItemProperties(backend, tempPath, tempPersistentId);
    if (FAILED(hr))
    {
        if (tempPuidMissing)
        {
            tempPuidMissing->store(true, std::memory_order_release);
        }
        Debug::Perf::EmitValue(L"mtp.overwrite.temp_puid_missing", 1u, hr);
        return hr;
    }
    if (tempPuidPresent)
    {
        tempPuidPresent->store(true, std::memory_order_release);
    }
    Debug::Perf::EmitValue(L"mtp.overwrite.temp_puid_present", 1u, S_OK);

    hr = RecordOverwriteJournalTempIdentity(
        journalContext, sourcePath, destinationPath, tempPath, 0u, "device-source", tempPersistentId, destinationPersistentId, journalToken);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_write_failed", 1u, hr);
        return hr;
    }

    cleanupTemp  = false;
    clearJournal = false;
    // R0c-OR3: identity-matched delete, never a path delete (see the writer path).
    RETURN_IF_FAILED(CheckBackendSession());
    hr = backend.DeleteItemByIdentity(destinationPath, destinationPersistentId, false);
    if (FAILED(hr))
    {
        // R0c-OR2: retain the verified temp and its identified journal entry (see the writer path).
        Debug::Perf::EmitValue(L"mtp.overwrite.delete_original_failed", 1u, hr);
        return hr;
    }

    hr = PublishVerifiedOverwriteTemp(backend, tempPath, destinationPath, tempPersistentId);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.rename_temp_failed", 1u, hr);
        return hr;
    }

    clearJournal = true;
    Debug::Perf::EmitValue(L"mtp.overwrite.temp_swap_committed", 1u, S_OK);
    Debug::Perf::EmitValue(L"mtp.overwrite.device_source_temp_swap_committed", 1u, S_OK);

    if (moveSource)
    {
        RETURN_IF_FAILED(CheckBackendSession());
        hr = backend.DeleteItemByIdentity(sourcePath, sourcePersistentId, false);
        if (FAILED(hr))
        {
            Debug::Perf::EmitValue(L"mtp.transfer.move_fallback_delete_source_failed", 1u, hr);
            return hr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) || hr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) ||
                           hr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)
                       ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)
                       : hr;
        }
    }

    return S_OK;
}

[[nodiscard]] bool TryGetJsonBool(yyjson_val* root, const char* key, bool& out) noexcept
{
    const Common::Json::MemberResult<bool> value = Common::Json::GetBoolMember(root, key, Common::Json::MemberRequirement::Required);
    if (! value.HasValue())
    {
        return false;
    }
    out = value.value;
    return true;
}

[[nodiscard]] bool TryGetJsonUInt32(yyjson_val* root, const char* key, uint32_t minValue, uint32_t maxValue, uint32_t& out) noexcept
{
    const Common::Json::MemberResult<uint64_t> value = Common::Json::GetUInt64Member(root,
                                                                                     key,
                                                                                     Common::Json::MemberRequirement::Required,
                                                                                     Common::Json::NumericStringPolicy::Reject,
                                                                                     Common::Json::UnsignedIntegerPolicy::RequireUnsignedStorage);
    if (! value.HasValue())
    {
        return false;
    }
    const uint64_t raw = value.value;
    if (raw < minValue || raw > maxValue)
    {
        return false;
    }

    out = static_cast<uint32_t>(raw);
    return true;
}

[[nodiscard]] bool TryGetJsonString(yyjson_val* root, const char* key, std::string& out) noexcept
{
    const Common::Json::MemberResult<std::string_view> value = Common::Json::GetStringMember(root, key, Common::Json::MemberRequirement::Required);
    if (! value.HasValue())
    {
        return false;
    }
    out.assign(value.value);
    return true;
}

[[nodiscard]] bool TryGetJsonStringWide(yyjson_val* root, const char* key, std::wstring& out) noexcept
{
    std::string text;
    if (! TryGetJsonString(root, key, text))
    {
        return false;
    }

    std::wstring wide = Utf16FromUtf8(text);
    if (wide.empty() && ! text.empty())
    {
        return false;
    }

    out = std::move(wide);
    return true;
}

[[nodiscard]] std::wstring DeviceRootFromConnectionSettings(std::wstring_view connectionHost, std::wstring_view connectionFriendlyName)
{
    if (connectionHost.empty())
    {
        return L"/";
    }

    return std::format(L"/{}", MtpDeviceRootComponent(connectionFriendlyName));
}

[[nodiscard]] bool IsConnectionRootPath(std::wstring_view normalizedPath) noexcept
{
    constexpr std::wstring_view kConnPrefix = L"/@conn:";
    return normalizedPath.size() >= kConnPrefix.size() && OrdinalString::EqualsNoCase(normalizedPath.substr(0, kConnPrefix.size()), kConnPrefix);
}

[[nodiscard]] std::wstring ConnectionPathSuffix(std::wstring_view normalizedPath)
{
    if (! IsConnectionRootPath(normalizedPath))
    {
        return NormalizeMtpPath(normalizedPath);
    }

    constexpr std::wstring_view kConnPrefix = L"/@conn:";
    const std::wstring_view rest            = normalizedPath.substr(kConnPrefix.size());
    const size_t slash                      = rest.find(L'/');
    if (slash == std::wstring_view::npos)
    {
        return L"/";
    }

    return NormalizeMtpPath(rest.substr(slash));
}

[[nodiscard]] std::wstring JoinRootAndChildPath(std::wstring_view rootPath, std::wstring_view childPath)
{
    const std::wstring root  = NormalizeMtpPath(rootPath);
    const std::wstring child = NormalizeMtpPath(childPath);
    if (root == L"/" || child == L"/")
    {
        return root == L"/" ? child : root;
    }

    return FileSystemMtpInternal::JoinPath(root, std::wstring_view(child).substr(1u));
}

[[nodiscard]] std::string NormalizeVerifyLevel(std::string value)
{
    if (value == "deviceReread" || value == "sizeOnly" || value == "transmitHash")
    {
        return value;
    }

    return "transmitHash";
}

[[nodiscard]] std::string HashHex(uint64_t value)
{
    return std::format("{:016X}", value);
}

[[nodiscard]] std::wstring FirstPathSegment(std::wstring_view normalizedPath)
{
    const std::wstring normalized = NormalizeMtpPath(normalizedPath);
    if (normalized.size() <= 1u)
    {
        return L"root";
    }

    const std::wstring_view rest(normalized.data() + 1u, normalized.size() - 1u);
    const size_t slash = rest.find(L'/');
    return std::wstring(slash == std::wstring_view::npos ? rest : rest.substr(0u, slash));
}

[[nodiscard]] std::wstring OverwriteJournalDeviceIdentity(std::wstring_view connectionDevicePuid,
                                                          std::wstring_view connectionHost,
                                                          std::wstring_view normalizedPath)
{
    if (! connectionDevicePuid.empty())
    {
        return std::wstring(connectionDevicePuid);
    }
    if (! connectionHost.empty())
    {
        return std::wstring(connectionHost);
    }

    std::wstring segment = FirstPathSegment(normalizedPath);
    if (segment.empty())
    {
        segment = L"root";
    }
    return segment;
}

[[nodiscard]] HRESULT GetLocalAppDataPath(std::wstring& localAppData) noexcept
{
    localAppData.clear();
    const DWORD required = GetEnvironmentVariableW(L"LOCALAPPDATA", nullptr, 0);
    if (required == 0)
    {
        const DWORD error = GetLastError();
        return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_PATH_NOT_FOUND : error);
    }

    std::wstring buffer(required, L'\0');
    const DWORD written = GetEnvironmentVariableW(L"LOCALAPPDATA", buffer.data(), required);
    if (written == 0 || written >= required)
    {
        const DWORD error = GetLastError();
        return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_INSUFFICIENT_BUFFER : error);
    }

    buffer.resize(written);
    localAppData = std::move(buffer);
    return S_OK;
}

[[nodiscard]] HRESULT EnsureDirectoryExists(std::wstring_view directoryPath) noexcept
{
    if (directoryPath.empty())
    {
        return E_INVALIDARG;
    }

    std::wstring path(directoryPath);
    std::replace(path.begin(), path.end(), L'/', L'\\');

    size_t pos = 0;
    if (path.size() >= 3u && path[1] == L':' && (path[2] == L'\\' || path[2] == L'/'))
    {
        pos = 3u;
    }

    while (pos <= path.size())
    {
        const size_t next          = path.find(L'\\', pos);
        const std::wstring current = next == std::wstring::npos ? path : path.substr(0u, next);
        if (! current.empty() && ! (current.size() == 2u && current[1] == L':'))
        {
            if (CreateDirectoryW(current.c_str(), nullptr) == 0)
            {
                const DWORD error = GetLastError();
                if (error != ERROR_ALREADY_EXISTS)
                {
                    return HRESULT_FROM_WIN32(error);
                }

                const DWORD attributes = GetFileAttributesW(current.c_str());
                if (attributes == INVALID_FILE_ATTRIBUTES || (attributes & FILE_ATTRIBUTE_DIRECTORY) == 0)
                {
                    return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
                }
            }
        }

        if (next == std::wstring::npos)
        {
            break;
        }
        pos = next + 1u;
    }

    return S_OK;
}

[[nodiscard]] HRESULT WriteUtf8FileAtomic(std::wstring_view path, std::string_view bytes) noexcept
{
    std::wstring target(path);
    if (target.empty())
    {
        return E_INVALIDARG;
    }

    Common::Files::LocalFileTransaction transaction;
    HRESULT hr = Common::Files::LocalFileTransaction::Create(
        std::filesystem::path(target), Common::Files::ExistingTargetPolicy::Replace, true, transaction, L".mtp-journal-");
    if (FAILED(hr))
    {
        return hr;
    }

    hr = transaction.Write(bytes);
    if (FAILED(hr))
    {
        return hr;
    }

    return transaction.Commit(bytes.size());
}

[[nodiscard]] bool IsMissingItemHr(HRESULT hr) noexcept
{
    return hr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || hr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
}

[[nodiscard]] HRESULT ReadUtf8File(std::wstring_view path, std::string& bytes) noexcept
{
    bytes.clear();
    std::wstring target(path);
    if (target.empty())
    {
        return E_INVALIDARG;
    }

    const std::wstring extendedTarget = Common::Paths::ToExtendedWin32Path(target);
    wil::unique_hfile file(CreateFileW(extendedTarget.c_str(),
                                       GENERIC_READ,
                                       FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                       nullptr,
                                       OPEN_EXISTING,
                                       FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS,
                                       nullptr));
    if (! file)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }

    FILE_ATTRIBUTE_TAG_INFO attributes{};
    if (GetFileInformationByHandleEx(file.get(), FileAttributeTagInfo, &attributes, sizeof(attributes)) == FALSE)
    {
        const DWORD error = GetLastError();
        return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_READ_FAULT : error);
    }
    if ((attributes.FileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0u)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    uint64_t fileSize    = 0u;
    const HRESULT sizeHr = Common::HandleIo::GetFileSizeBounded(file.get(), 256u * 1024u, fileSize);
    if (FAILED(sizeHr))
    {
        return sizeHr;
    }

    bytes.resize(static_cast<size_t>(fileSize));
    const HRESULT readHr = Common::HandleIo::ReadExact(file.get(), bytes.data(), bytes.size());
    if (readHr == HRESULT_FROM_WIN32(ERROR_HANDLE_EOF))
    {
        return HRESULT_FROM_WIN32(ERROR_READ_FAULT);
    }
    return readHr;
}

[[nodiscard]] HRESULT ParseOverwriteJournalEntry(std::string_view jsonUtf8, OverwriteJournalEntry& entry) noexcept
{
    entry = {};
    if (jsonUtf8.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    std::string jsonCopy(jsonUtf8);
    yyjson_doc* doc = yyjson_read_opts(jsonCopy.data(), jsonCopy.size(), YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM, nullptr, nullptr);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    auto freeDoc = wil::scope_exit([&]() noexcept { yyjson_doc_free(doc); });

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    yyjson_val* schemaVersion = yyjson_obj_get(root, "schemaVersion");
    if (! schemaVersion || ! yyjson_is_uint(schemaVersion) || yyjson_get_uint(schemaVersion) > std::numeric_limits<uint32_t>::max())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    entry.schemaVersion = static_cast<uint32_t>(yyjson_get_uint(schemaVersion));
    if (entry.schemaVersion != 1u && entry.schemaVersion != 2u && entry.schemaVersion != 3u)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    yyjson_val* entries = yyjson_obj_get(root, "entries");
    if (! entries || ! yyjson_is_arr(entries) || yyjson_arr_size(entries) == 0u)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    yyjson_val* firstEntry = yyjson_arr_get(entries, 0);
    if (! firstEntry || ! yyjson_is_obj(firstEntry))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    if (! TryGetJsonString(firstEntry, "phase", entry.phase) || ! TryGetJsonStringWide(firstEntry, "devicePuid", entry.deviceIdentity) ||
        ! TryGetJsonStringWide(firstEntry, "destinationPath", entry.destinationPath) || ! TryGetJsonStringWide(firstEntry, "tempPath", entry.tempPath))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    static_cast<void>(TryGetJsonStringWide(firstEntry, "sourcePath", entry.sourcePath));

    yyjson_val* declaredSizeBytes = yyjson_obj_get(firstEntry, "declaredSizeBytes");
    if (declaredSizeBytes)
    {
        if (! yyjson_is_uint(declaredSizeBytes))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
        entry.hasDeclaredSizeBytes = true;
        entry.declaredSizeBytes    = yyjson_get_uint(declaredSizeBytes);
    }

    yyjson_val* journalTimestamp = yyjson_obj_get(firstEntry, "journalTimestampFileTimeUtc");
    if (journalTimestamp)
    {
        if (! yyjson_is_uint(journalTimestamp) || yyjson_get_uint(journalTimestamp) > static_cast<uint64_t>((std::numeric_limits<__int64>::max)()))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
        entry.hasJournalTimestampFileTimeUtc = true;
        entry.journalTimestampFileTimeUtc    = static_cast<__int64>(yyjson_get_uint(journalTimestamp));
    }

    static_cast<void>(TryGetJsonString(firstEntry, "sourceTransmitHashHex", entry.sourceTransmitHashHex));
    static_cast<void>(TryGetJsonStringWide(firstEntry, "tempPuid", entry.tempPuid));
    static_cast<void>(TryGetJsonStringWide(firstEntry, "destinationPuid", entry.destinationPuid));

    yyjson_val* replayAttemptCount = yyjson_obj_get(firstEntry, "replayAttemptCount");
    if (replayAttemptCount)
    {
        if (! yyjson_is_uint(replayAttemptCount) || yyjson_get_uint(replayAttemptCount) > std::numeric_limits<uint32_t>::max())
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
        entry.replayAttemptCount = static_cast<uint32_t>(yyjson_get_uint(replayAttemptCount));
    }

    entry.destinationPath = NormalizeMtpPath(entry.destinationPath);
    entry.tempPath        = NormalizeMtpPath(entry.tempPath);
    if (entry.deviceIdentity.empty() || entry.destinationPath == L"/" || entry.tempPath == L"/" || entry.destinationPath.empty() || entry.tempPath.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    return S_OK;
}

[[nodiscard]] std::wstring OverwriteJournalCacheIdentity(std::wstring_view deviceIdentity)
{
    // The journal root is part of the cache identity. Production normally has one stable
    // LOCALAPPDATA root, while selftests and portable hosts can redirect it between sessions;
    // an "absent" observation from one root must not suppress replay in another root.
    std::wstring identity;
    std::wstring localAppData;
    if (SUCCEEDED(GetLocalAppDataPath(localAppData)) && ! localAppData.empty())
    {
        std::replace(localAppData.begin(), localAppData.end(), L'/', L'\\');
        std::transform(
            localAppData.begin(), localAppData.end(), localAppData.begin(), [](wchar_t ch) noexcept { return static_cast<wchar_t>(std::towlower(ch)); });
        identity.reserve(localAppData.size() + deviceIdentity.size() + 1u);
        identity.append(localAppData);
        identity.push_back(L'|');
    }
    identity.append(deviceIdentity.empty() ? std::wstring_view(L"unknown") : deviceIdentity);
    return identity;
}

[[nodiscard]] OverwriteJournalCacheState CaptureOverwriteJournalCacheState(std::wstring_view deviceIdentity)
{
    const std::wstring identity = OverwriteJournalCacheIdentity(deviceIdentity);
    std::lock_guard lock(g_overwriteJournalAbsentMutex);
    return g_overwriteJournalCacheStates[identity];
}

[[nodiscard]] uint64_t BeginOverwriteJournalWrite(std::wstring_view deviceIdentity)
{
    const std::wstring identity = OverwriteJournalCacheIdentity(deviceIdentity);
    std::lock_guard lock(g_overwriteJournalAbsentMutex);
    OverwriteJournalCacheState& state = g_overwriteJournalCacheStates[identity];
    ++state.generation;
    state.absent = false;
    return state.generation;
}

[[nodiscard]] bool MarkOverwriteJournalAbsent(std::wstring_view deviceIdentity, uint64_t observedGeneration)
{
    const std::wstring identity = OverwriteJournalCacheIdentity(deviceIdentity);
    std::lock_guard lock(g_overwriteJournalAbsentMutex);
    OverwriteJournalCacheState& state = g_overwriteJournalCacheStates[identity];
    if (state.generation != observedGeneration)
    {
        return false;
    }
    state.absent = true;
    return true;
}

[[nodiscard]] HRESULT WriteOverwriteJournalEntry(const OverwriteJournalContext& context,
                                                 const OverwriteJournalEntry& entry,
                                                 uint32_t replayAttemptCount,
                                                 OverwriteJournalToken& token) noexcept
{
    const uint64_t cacheGeneration = BeginOverwriteJournalWrite(context.deviceIdentity);
    if (context.failWrites)
    {
        return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    }

    std::wstring journalPath;
    HRESULT hr = GetOverwriteJournalPath(context, journalPath);
    if (FAILED(hr))
    {
        return hr;
    }

    const std::string phase                 = entry.phase.empty() ? "planned" : entry.phase;
    const uint64_t declaredSizeBytes        = entry.hasDeclaredSizeBytes ? entry.declaredSizeBytes : 0u;
    const __int64 journalTimestamp          = entry.hasJournalTimestampFileTimeUtc ? entry.journalTimestampFileTimeUtc : NowFileTime64();
    const std::string sourceTransmitHashHex = entry.sourceTransmitHashHex.empty() ? "replay-retry" : entry.sourceTransmitHashHex;
    std::string tempPuidJson;
    if (! entry.tempPuid.empty())
    {
        tempPuidJson = std::format(R"json(,"tempPuid":"{}")json", JsonEscapeUtf8(Utf8FromUtf16(entry.tempPuid)));
    }
    std::string destinationPuidJson;
    if (! entry.destinationPuid.empty())
    {
        destinationPuidJson = std::format(R"json(,"destinationPuid":"{}")json", JsonEscapeUtf8(Utf8FromUtf16(entry.destinationPuid)));
    }

    const std::string json = std::format(
        R"json({{"schemaVersion":3,"entries":[{{"phase":"{}","devicePuid":"{}","sourcePath":"{}","destinationPath":"{}","tempPath":"{}","declaredSizeBytes":{},"sourceTransmitHashHex":"{}","journalTimestampFileTimeUtc":{},"replayAttemptCount":{}{}{} }}]}})json",
        JsonEscapeUtf8(phase),
        JsonEscapeUtf8(Utf8FromUtf16(context.deviceIdentity)),
        JsonEscapeUtf8(Utf8FromUtf16(entry.sourcePath)),
        JsonEscapeUtf8(Utf8FromUtf16(entry.destinationPath)),
        JsonEscapeUtf8(Utf8FromUtf16(entry.tempPath)),
        declaredSizeBytes,
        JsonEscapeUtf8(sourceTransmitHashHex),
        static_cast<long long>(journalTimestamp),
        replayAttemptCount,
        tempPuidJson,
        destinationPuidJson);

    hr = WriteUtf8FileAtomic(journalPath, json);
    if (SUCCEEDED(hr))
    {
        token.path            = std::move(journalPath);
        token.deviceIdentity  = context.deviceIdentity;
        token.cacheGeneration = cacheGeneration;
        token.recorded        = true;
    }
    return hr;
}

[[nodiscard]] HRESULT GetOverwriteJournalPath(const OverwriteJournalContext& context, std::wstring& path) noexcept
{
    path.clear();

    std::wstring localAppData;
    HRESULT hr = GetLocalAppDataPath(localAppData);
    if (FAILED(hr))
    {
        return hr;
    }

    const std::wstring identity   = context.deviceIdentity.empty() ? std::wstring(L"unknown") : context.deviceIdentity;
    const std::wstring deviceHash = FormatMtpIdentityHash(identity);
    const std::wstring directory  = localAppData + L"\\RedSalamander\\PluginState\\FileSystemMtp\\" + deviceHash;
    hr                            = EnsureDirectoryExists(directory);
    if (FAILED(hr))
    {
        return hr;
    }

    path = directory + L"\\overwrite-journal.json";
    return S_OK;
}

[[nodiscard]] HRESULT RecordOverwriteJournalIntent(const OverwriteJournalContext& context,
                                                   std::wstring_view sourcePath,
                                                   std::wstring_view destinationPath,
                                                   std::wstring_view tempPath,
                                                   uint64_t declaredSizeBytes,
                                                   std::string_view sourceTransmitHashHex,
                                                   OverwriteJournalToken& token) noexcept
{
    token = {};
    OverwriteJournalEntry entry{
        .schemaVersion                  = 3u,
        .phase                          = "planned",
        .deviceIdentity                 = context.deviceIdentity,
        .sourcePath                     = NormalizeMtpPath(sourcePath),
        .destinationPath                = NormalizeMtpPath(destinationPath),
        .tempPath                       = NormalizeMtpPath(tempPath),
        .hasDeclaredSizeBytes           = true,
        .declaredSizeBytes              = declaredSizeBytes,
        .hasJournalTimestampFileTimeUtc = true,
        .journalTimestampFileTimeUtc    = NowFileTime64(),
        .sourceTransmitHashHex          = std::string(sourceTransmitHashHex),
    };
    const HRESULT hr = WriteOverwriteJournalEntry(context, entry, 0u, token);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_write_failed", 1u, hr);
        return hr;
    }

    Debug::Perf::EmitValue(L"mtp.overwrite.journal_intent_recorded", 1u, S_OK);
    return S_OK;
}

[[nodiscard]] HRESULT RecordOverwriteJournalTempIdentity(const OverwriteJournalContext& context,
                                                         std::wstring_view sourcePath,
                                                         std::wstring_view destinationPath,
                                                         std::wstring_view tempPath,
                                                         uint64_t declaredSizeBytes,
                                                         std::string_view sourceTransmitHashHex,
                                                         std::wstring_view tempPuid,
                                                         std::wstring_view destinationPuid,
                                                         OverwriteJournalToken& token) noexcept
{
    if (tempPuid.empty() || destinationPuid.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    OverwriteJournalEntry entry{
        .schemaVersion                  = 3u,
        .phase                          = "identified",
        .deviceIdentity                 = context.deviceIdentity,
        .sourcePath                     = NormalizeMtpPath(sourcePath),
        .destinationPath                = NormalizeMtpPath(destinationPath),
        .tempPath                       = NormalizeMtpPath(tempPath),
        .hasDeclaredSizeBytes           = true,
        .declaredSizeBytes              = declaredSizeBytes,
        .hasJournalTimestampFileTimeUtc = true,
        .journalTimestampFileTimeUtc    = NowFileTime64(),
        .sourceTransmitHashHex          = std::string(sourceTransmitHashHex),
        .tempPuid                       = std::wstring(tempPuid),
        .destinationPuid                = std::wstring(destinationPuid),
    };
    const HRESULT hr = WriteOverwriteJournalEntry(context, entry, 0u, token);
    if (SUCCEEDED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_temp_identity_recorded", 1u, S_OK);
    }
    return hr;
}

enum class DeviceSourceOperation : uint8_t
{
    Copy,
    Move,
    Rename,
};

HRESULT ExecuteDeviceSourceOperation(IMtpBackend& backend,
                                     DeviceSourceOperation operation,
                                     std::wstring_view sourcePath,
                                     std::wstring_view destinationPath,
                                     bool allowOverwrite,
                                     std::string_view verifyLevel,
                                     bool createdObjectPuidUnsupported,
                                     const OverwriteJournalContext& journalContext,
                                     const std::shared_ptr<std::atomic_bool>& tempPuidMissing,
                                     const std::shared_ptr<std::atomic_bool>& tempPuidPresent) noexcept
{
    unsigned long destinationAttributes = 0;
    bool destinationExisted             = false;
    if (allowOverwrite)
    {
        backend.RefreshPathOccupancy(destinationPath); // R0c-OR2: live occupancy for the replace decision
        const HRESULT destinationHr = backend.GetAttributes(destinationPath, destinationAttributes);
        if (SUCCEEDED(destinationHr))
        {
            destinationExisted = true;
        }
        else if (destinationHr != HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) && destinationHr != HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND))
        {
            return destinationHr;
        }
    }

    if (destinationExisted)
    {
        if (operation == DeviceSourceOperation::Rename && sourcePath == destinationPath)
        {
            return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
        }

        unsigned long sourceAttributes = 0;
        RETURN_IF_FAILED(backend.GetAttributes(sourcePath, sourceAttributes));
        const bool sourceDirectory      = (sourceAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
        const bool destinationDirectory = (destinationAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
        if (destinationDirectory || sourceDirectory)
        {
            // The temp-swap overwrite protocol is file-only; reject type-changing directory overwrites before any mutation.
            return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
        }
        if (createdObjectPuidUnsupported)
        {
            const HRESULT blockedHr = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            Debug::Perf::EmitValue(L"mtp.overwrite.temp_puid_policy_blocked", 1u, blockedHr);
            return blockedHr;
        }

        return CommitDeviceSourceOverwriteWithTempSwap(
            backend, sourcePath, destinationPath, operation != DeviceSourceOperation::Copy, verifyLevel, journalContext, tempPuidMissing, tempPuidPresent);
    }

    switch (operation)
    {
        case DeviceSourceOperation::Copy: return backend.CopyItem(sourcePath, destinationPath, false);
        case DeviceSourceOperation::Move: return backend.MoveItem(sourcePath, destinationPath, false);
        case DeviceSourceOperation::Rename: return backend.RenameItem(sourcePath, destinationPath, false);
    }
    return E_UNEXPECTED;
}

void ClearOverwriteJournalIntent(OverwriteJournalToken& token) noexcept
{
    if (! token.recorded || token.path.empty())
    {
        return;
    }

    if (DeleteFileW(token.path.c_str()) == 0)
    {
        const DWORD error = GetLastError();
        if (error != ERROR_FILE_NOT_FOUND && error != ERROR_PATH_NOT_FOUND)
        {
            Debug::Perf::EmitValue(L"mtp.overwrite.journal_clear_failed", 1u, HRESULT_FROM_WIN32(error));
            return;
        }
    }

    token.recorded = false;
    static_cast<void>(MarkOverwriteJournalAbsent(token.deviceIdentity, token.cacheGeneration));
    Debug::Perf::EmitValue(L"mtp.overwrite.journal_cleared", 1u, S_OK);
}

[[nodiscard]] HRESULT QuarantineOverwriteJournalIntent(OverwriteJournalToken& token) noexcept
{
    if (! token.recorded || token.path.empty())
    {
        return S_OK;
    }

    std::wstring stalePath;
    DWORD quarantineError = ERROR_ALREADY_EXISTS;
    for (uint32_t attempt = 0u; attempt < 64u; ++attempt)
    {
        stalePath = attempt == 0u ? token.path + L".stale" : std::format(L"{}.stale.{}", token.path, attempt);
        if (MoveFileExW(token.path.c_str(), stalePath.c_str(), MOVEFILE_WRITE_THROUGH) != 0)
        {
            quarantineError = ERROR_SUCCESS;
            break;
        }

        quarantineError = GetLastError();
        if (quarantineError != ERROR_ALREADY_EXISTS && quarantineError != ERROR_FILE_EXISTS)
        {
            break;
        }
    }
    if (quarantineError != ERROR_SUCCESS && quarantineError != ERROR_FILE_NOT_FOUND && quarantineError != ERROR_PATH_NOT_FOUND)
    {
        const HRESULT hr = HRESULT_FROM_WIN32(quarantineError);
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_stale_quarantine_failed", 1u, hr);
        return hr;
    }

    token.recorded = false;
    static_cast<void>(MarkOverwriteJournalAbsent(token.deviceIdentity, token.cacheGeneration));
    Debug::Warning(L"FileSystemMtp: preserved an untrusted overwrite recovery journal at '{}'.", stalePath);
    Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_stale_quarantined", 1u, S_OK);
    return S_OK;
}

struct ExactJournalObject
{
    std::wstring path;
    uint32_t matchCount = 0u;
    std::wstring destinationPuid;
    uint32_t destinationPathMatchCount = 0u;
    uint32_t enumeratedCount           = 0u;
};

[[nodiscard]] HRESULT FindExactJournalObject(IMtpBackend& backend, const OverwriteJournalEntry& entry, ExactJournalObject& exactObject) noexcept
{
    exactObject                   = {};
    const std::wstring parentPath = ParentPath(entry.tempPath);
    if (parentPath.empty() || parentPath == entry.tempPath || ParentPath(entry.destinationPath) != parentPath)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    std::vector<MtpItem> items;
    RETURN_IF_FAILED(backend.EnumerateDirectory(parentPath, items));
    exactObject.enumeratedCount = static_cast<uint32_t>((std::min)(items.size(), static_cast<size_t>(std::numeric_limits<uint32_t>::max())));
    for (const MtpItem& item : items)
    {
        const std::wstring itemPath = FileSystemMtpInternal::JoinPath(parentPath, item.name);
        if (itemPath == entry.destinationPath)
        {
            if (exactObject.destinationPathMatchCount != std::numeric_limits<uint32_t>::max())
            {
                ++exactObject.destinationPathMatchCount;
            }
            if (exactObject.destinationPathMatchCount == 1u)
            {
                exactObject.destinationPuid = item.persistentId;
            }
        }

        if (item.persistentId == entry.tempPuid)
        {
            if (exactObject.matchCount != std::numeric_limits<uint32_t>::max())
            {
                ++exactObject.matchCount;
            }
            if (exactObject.matchCount == 1u)
            {
                exactObject.path = itemPath;
            }
        }
    }
    return S_OK;
}

[[nodiscard]] HRESULT RetainOrQuarantineOverwriteJournal(const OverwriteJournalContext& context,
                                                         OverwriteJournalToken& token,
                                                         const OverwriteJournalEntry& entry,
                                                         uint32_t retainedCandidateCount) noexcept
{
    const uint32_t nextAttempt =
        entry.replayAttemptCount >= kOverwriteJournalRetainedReplayLimit ? kOverwriteJournalRetainedReplayLimit : entry.replayAttemptCount + 1u;
    if (nextAttempt >= kOverwriteJournalRetainedReplayLimit)
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_stale_retained_terminal", retainedCandidateCount, S_OK);
        return QuarantineOverwriteJournalIntent(token);
    }

    const HRESULT hr = WriteOverwriteJournalEntry(context, entry, nextAttempt, token);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_failed", 1u, hr);
        return hr;
    }

    Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_stale_retained", retainedCandidateCount, S_OK);
    return S_OK;
}

[[nodiscard]] HRESULT ReplayOverwriteJournal(IMtpBackend& backend, const OverwriteJournalContext& context) noexcept
{
    RETURN_IF_FAILED(CheckBackendSession());
    const OverwriteJournalCacheState cacheState = CaptureOverwriteJournalCacheState(context.deviceIdentity);
    if (cacheState.absent)
    {
        return S_OK;
    }
    if (context.mutatingCommand)
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_mutating_replay_probe", 1u, S_OK);
    }

    std::wstring journalPath;
    HRESULT hr = GetOverwriteJournalPath(context, journalPath);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_unavailable", 1u, hr);
        return S_OK;
    }

    std::string jsonUtf8;
#if defined(ENABLE_TESTS)
    static_cast<void>(g_overwriteJournalFilesystemProbes.fetch_add(1u, std::memory_order_acq_rel));
#endif
    hr = ReadUtf8File(journalPath, jsonUtf8);
    if (IsMissingItemHr(hr))
    {
        static_cast<void>(MarkOverwriteJournalAbsent(context.deviceIdentity, cacheState.generation));
        return S_OK;
    }
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_failed", 1u, hr);
        return hr;
    }

    OverwriteJournalToken token{.path = journalPath, .deviceIdentity = context.deviceIdentity, .cacheGeneration = cacheState.generation, .recorded = true};
    OverwriteJournalEntry entry;
    hr = ParseOverwriteJournalEntry(jsonUtf8, entry);
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_failed", 1u, hr);
        return QuarantineOverwriteJournalIntent(token);
    }

    if (entry.schemaVersion != 3u || entry.phase != "identified" || entry.tempPuid.empty() || entry.destinationPuid.empty() ||
        entry.deviceIdentity != context.deviceIdentity)
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_authority_rejected", 1u, HRESULT_FROM_WIN32(ERROR_INVALID_DATA));
        return QuarantineOverwriteJournalIntent(token);
    }

    ExactJournalObject exactObject;
    hr = FindExactJournalObject(backend, entry, exactObject);
    RETURN_IF_FAILED(CheckBackendSession());
    if (FAILED(hr))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_failed", 1u, hr);
        if (hr == HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED))
            return hr;
        if (hr == HRESULT_FROM_WIN32(ERROR_INVALID_DATA))
        {
            return QuarantineOverwriteJournalIntent(token);
        }
        const HRESULT retainHr = RetainOrQuarantineOverwriteJournal(context, token, entry, 0u);
        if (FAILED(retainHr))
        {
            return retainHr;
        }
        return hr;
    }
    Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_enumerated_count", exactObject.enumeratedCount, S_OK);

    if (exactObject.matchCount != 1u || (exactObject.path != entry.tempPath && exactObject.path != entry.destinationPath))
    {
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_authority_rejected", exactObject.matchCount, HRESULT_FROM_WIN32(ERROR_DUP_NAME));
        return QuarantineOverwriteJournalIntent(token);
    }

    if (exactObject.path == entry.destinationPath)
    {
        if (exactObject.destinationPathMatchCount != 1u || exactObject.destinationPuid != entry.tempPuid)
            return QuarantineOverwriteJournalIntent(token);
        Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_completed_exact", 1u, S_OK);
        ClearOverwriteJournalIntent(token);
        return S_OK;
    }

    if (exactObject.destinationPathMatchCount > 1u || (exactObject.destinationPathMatchCount == 1u && exactObject.destinationPuid != entry.destinationPuid))
    {
        Debug::Perf::EmitValue(
            L"mtp.overwrite.journal_replay_destination_identity_rejected", exactObject.destinationPathMatchCount, HRESULT_FROM_WIN32(ERROR_INVALID_DATA));
        return QuarantineOverwriteJournalIntent(token);
    }

    if (exactObject.destinationPathMatchCount == 1u)
    {
        // R0c-OR3: replay removes the leftover temp (found by its journaled identity) only through
        // that identity as well, never by path.
        hr = backend.DeleteItemByIdentity(exactObject.path, entry.tempPuid, false);
        RETURN_IF_FAILED(CheckBackendSession());
        if (SUCCEEDED(hr))
        {
            Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_temp_removed", 1u, S_OK);
            ClearOverwriteJournalIntent(token);
            return S_OK;
        }
    }
    else
    {
        hr = PublishVerifiedOverwriteTemp(backend, exactObject.path, entry.destinationPath, entry.tempPuid);
        if (SUCCEEDED(hr))
        {
            Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_temp_committed", 1u, S_OK);
            ClearOverwriteJournalIntent(token);
            return S_OK;
        }
    }

    Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_failed", 1u, hr);
    if (hr == HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED))
        return hr;
    const HRESULT retainHr = RetainOrQuarantineOverwriteJournal(context, token, entry, exactObject.matchCount);
    if (FAILED(retainHr))
    {
        return retainHr;
    }
    Debug::Perf::EmitValue(L"mtp.overwrite.journal_replay_retry_scheduled", entry.replayAttemptCount + 1u, hr);
    return hr;
}

class MtpStagedPayload final
{
public:
    MtpStagedPayload()                                   = default;
    MtpStagedPayload(const MtpStagedPayload&)            = delete;
    MtpStagedPayload& operator=(const MtpStagedPayload&) = delete;

    [[nodiscard]] static HRESULT Create(wil::unique_hfile file, uint64_t sizeBytes, uint64_t transmitHash, std::shared_ptr<MtpStagedPayload>& payload) noexcept
    {
        payload.reset();
        if (! file)
        {
            return E_HANDLE;
        }
        if (FlushFileBuffers(file.get()) == FALSE)
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }

        auto created           = std::make_shared<MtpStagedPayload>();
        created->_file         = std::move(file);
        created->_sizeBytes    = sizeBytes;
        created->_transmitHash = transmitHash;

        payload = std::move(created);
        return S_OK;
    }

    [[nodiscard]] HANDLE Handle() const noexcept
    {
        return _file.get();
    }

    [[nodiscard]] uint64_t SizeBytes() const noexcept
    {
        return _sizeBytes;
    }

    [[nodiscard]] uint64_t TransmitHash() const noexcept
    {
        return _transmitHash;
    }

private:
    wil::unique_hfile _file;
    uint64_t _sizeBytes    = 0u;
    uint64_t _transmitHash = 1469598103934665603ull;
};

class MtpBufferedWriter final : public IFileWriter, public IFileWriterExpectedReplacement
{
public:
    MtpBufferedWriter(FileSystemMtp* owner, std::wstring path, FileSystemFlags flags, wil::unique_hfile stagingFile) noexcept
        : _owner(owner),
          _path(std::move(path)),
          _flags(flags),
          _stagingFile(std::move(stagingFile))
    {
    }

    MtpBufferedWriter(const MtpBufferedWriter&)            = delete;
    MtpBufferedWriter(MtpBufferedWriter&&)                 = delete;
    MtpBufferedWriter& operator=(const MtpBufferedWriter&) = delete;
    MtpBufferedWriter& operator=(MtpBufferedWriter&&)      = delete;

    ~MtpBufferedWriter() = default;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (! ppvObject)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileWriter))
        {
            *ppvObject = static_cast<IFileWriter*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileWriterExpectedReplacement))
        {
            *ppvObject = static_cast<IFileWriterExpectedReplacement*>(this);
            AddRef();
            return S_OK;
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    // R3-1 / C9: the host hands the occupant it showed the user, after CreateFileWriter and before the
    // first Write. The occupant is resolved live now and its persistent ID is the only identity the
    // commit will delete; a name that is gone, a different object, or a changed last-write time is
    // refused here with ERROR_REVISION_MISMATCH.
    HRESULT STDMETHODCALLTYPE SetExpectedReplacement(const FileSystemBasicInformation* expected) noexcept override
    {
        if (! expected || expected->sizeBytes < sizeof(FileSystemBasicInformation))
        {
            return E_INVALIDARG;
        }
        if ((_flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) == 0 || _committed || _position != 0u)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }
        if (! _owner)
        {
            return E_FAIL;
        }
        std::wstring persistentId;
        const HRESULT hr = _owner->ResolveReplaceOccupant(_path, *expected, persistentId);
        if (FAILED(hr))
        {
            return hr;
        }
        _expectedDestinationPersistentId = std::move(persistentId);
        return S_OK;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (result == 0)
        {
            delete this;
        }
        return result;
    }

    HRESULT STDMETHODCALLTYPE GetPosition(uint64_t* positionBytes) noexcept override
    {
        if (! positionBytes)
        {
            return E_POINTER;
        }

        *positionBytes = _position;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Write(const void* buffer, unsigned long bytesToWrite, unsigned long* bytesWritten) noexcept override
    {
        if (! bytesWritten)
        {
            return E_POINTER;
        }
        *bytesWritten = 0;
        if (! buffer && bytesToWrite > 0)
        {
            return E_POINTER;
        }
        if (_committed)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }
        if (FAILED(_failedHr))
        {
            return _failedHr;
        }
        if (! _stagingFile)
        {
            _failedHr = E_HANDLE;
            return _failedHr;
        }
        if (bytesToWrite > (std::numeric_limits<uint64_t>::max)() - _position)
        {
            _failedHr = HRESULT_FROM_WIN32(ERROR_FILE_TOO_LARGE);
            return _failedHr;
        }

        const HRESULT writeHr = Common::HandleIo::WriteAll(_stagingFile.get(), buffer, bytesToWrite);
        if (FAILED(writeHr))
        {
            _failedHr = writeHr;
            return _failedHr;
        }
        const auto* bytes = static_cast<const std::byte*>(buffer);
        for (unsigned long index = 0u; index < bytesToWrite; ++index)
        {
            _transmitHash ^= static_cast<uint64_t>(std::to_integer<unsigned char>(bytes[index]));
            _transmitHash *= 1099511628211ull;
        }
        _position += static_cast<uint64_t>(bytesToWrite);
        *bytesWritten = bytesToWrite;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Commit() noexcept override
    {
        if (_committed)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }
        if (! _owner)
        {
            return E_FAIL;
        }

        _committed = true;
        std::shared_ptr<MtpStagedPayload> payload;
        const HRESULT payloadHr = MtpStagedPayload::Create(std::move(_stagingFile), _position, _transmitHash, payload);
        if (FAILED(payloadHr))
        {
            return payloadHr;
        }
        Debug::Perf::EmitValue(L"mtp.writer.private_payload_buffer_high_water_bytes", 0u, S_OK);
        return _owner->CommitFileWriter(
            _path, _flags, payload->Handle(), payload->SizeBytes(), payload->TransmitHash(), _expectedDestinationPersistentId, payload);
    }

private:
    std::atomic_ulong _refCount{1};
    wil::com_ptr<FileSystemMtp> _owner;
    std::wstring _path;
    FileSystemFlags _flags = FILESYSTEM_FLAG_NONE;
    wil::unique_hfile _stagingFile;
    uint64_t _position     = 0u;
    uint64_t _transmitHash = 1469598103934665603ull;
    HRESULT _failedHr      = S_OK;
    bool _committed        = false;
    std::wstring _expectedDestinationPersistentId; // C9: the occupant the host showed, resolved live at SetExpectedReplacement
};

class SingleItemIndexCallback final : public IFileSystemCallback
{
public:
    SingleItemIndexCallback(IFileSystemCallback* inner, unsigned long itemIndex) noexcept : _inner(inner), _itemIndex(itemIndex)
    {
    }

    HRESULT STDMETHODCALLTYPE FileSystemProgress(FileSystemOperation operationType,
                                                 unsigned long totalItems,
                                                 unsigned long completedItems,
                                                 uint64_t totalBytes,
                                                 uint64_t completedBytes,
                                                 const wchar_t* currentSourcePath,
                                                 const wchar_t* currentDestinationPath,
                                                 uint64_t currentItemTotalBytes,
                                                 uint64_t currentItemCompletedBytes,
                                                 FileSystemOptions* options,
                                                 uint64_t progressStreamId,
                                                 void* cookie) noexcept override
    {
        return _inner ? _inner->FileSystemProgress(operationType,
                                                   totalItems,
                                                   completedItems,
                                                   totalBytes,
                                                   completedBytes,
                                                   currentSourcePath,
                                                   currentDestinationPath,
                                                   currentItemTotalBytes,
                                                   currentItemCompletedBytes,
                                                   options,
                                                   progressStreamId,
                                                   cookie)
                      : S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemItemCompleted(FileSystemOperation operationType,
                                                      unsigned long itemIndex,
                                                      const wchar_t* sourcePath,
                                                      const wchar_t* destinationPath,
                                                      HRESULT status,
                                                      const FileSystemItemMutationResult* mutationResult,
                                                      FileSystemOptions* options,
                                                      void* cookie) noexcept override
    {
        static_cast<void>(itemIndex);
        return _inner ? _inner->FileSystemItemCompleted(operationType, _itemIndex, sourcePath, destinationPath, status, mutationResult, options, cookie) : S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemShouldCancel(BOOL* pCancel, void* cookie) noexcept override
    {
        return _inner ? _inner->FileSystemShouldCancel(pCancel, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE FileSystemIssue(FileSystemOperation operationType,
                                              const wchar_t* sourcePath,
                                              const wchar_t* destinationPath,
                                              HRESULT status,
                                              FileSystemIssueAction* action,
                                              IFileSystemBoundObject** expectedDestination,
                                              FileSystemOptions* options,
                                              void* cookie) noexcept override
    {
        return _inner ? _inner->FileSystemIssue(operationType, sourcePath, destinationPath, status, action, expectedDestination, options, cookie) : E_POINTER;
    }

private:
    IFileSystemCallback* _inner = nullptr;
    unsigned long _itemIndex    = 0;
};

struct MtpBackendCommandStatus
{
    MtpBackendCommandStatus() = default;

    MtpBackendCommandStatus(const MtpBackendCommandStatus&)            = delete;
    MtpBackendCommandStatus(MtpBackendCommandStatus&&)                 = delete;
    MtpBackendCommandStatus& operator=(const MtpBackendCommandStatus&) = delete;
    MtpBackendCommandStatus& operator=(MtpBackendCommandStatus&&)      = delete;

    std::mutex mutex;
    std::condition_variable cv;
    bool completed = false;
    HRESULT hr     = E_PENDING;
};

void CompleteMtpBackendCommandStatus(const std::shared_ptr<MtpBackendCommandStatus>& status, HRESULT hr) noexcept
{
    if (! status)
    {
        return;
    }

    {
        std::lock_guard statusLock(status->mutex);
        status->hr        = hr;
        status->completed = true;
    }
    status->cv.notify_all();
}

struct MtpQuarantinedCommand
{
    MtpQuarantinedCommand(std::jthread commandWorker, std::shared_ptr<MtpBackendCommandStatus> commandStatus) noexcept
        : worker(std::move(commandWorker)),
          status(std::move(commandStatus))
    {
    }

    MtpQuarantinedCommand(const MtpQuarantinedCommand&)                = delete;
    MtpQuarantinedCommand(MtpQuarantinedCommand&&) noexcept            = default;
    MtpQuarantinedCommand& operator=(const MtpQuarantinedCommand&)     = delete;
    MtpQuarantinedCommand& operator=(MtpQuarantinedCommand&&) noexcept = default;

    std::jthread worker;
    std::shared_ptr<MtpBackendCommandStatus> status;
};

[[nodiscard]] std::atomic_uint32_t& MtpPendingCancelRequests() noexcept;

struct MtpBackendCancelRequest
{
    MtpBackendCancelRequest()                                          = default;
    MtpBackendCancelRequest(const MtpBackendCancelRequest&)            = delete;
    MtpBackendCancelRequest& operator=(const MtpBackendCancelRequest&) = delete;
    MtpBackendCancelRequest(MtpBackendCancelRequest&&)                 = delete;
    MtpBackendCancelRequest& operator=(MtpBackendCancelRequest&&)      = delete;

    std::shared_ptr<IMtpBackend> backend;
    wil::unique_hmodule moduleKeepAlive;

    void Execute(PTP_CALLBACK_INSTANCE instance) noexcept
    {
        if (backend)
        {
            backend->RequestCancel();
            backend.reset();
        }

        static_cast<void>(MtpPendingCancelRequests().fetch_sub(1u, std::memory_order_acq_rel));
        if (moduleKeepAlive)
        {
            TransferModulePinToCallbackReturn(instance, moduleKeepAlive);
        }
    }
};

[[nodiscard]] std::atomic_uint32_t& MtpPendingCancelRequests() noexcept
{
    static auto* pending = new std::atomic_uint32_t{0u};
    return *pending;
}

[[nodiscard]] std::mutex& MtpQuarantineMutex() noexcept
{
    static auto* mutex = new std::mutex();
    return *mutex;
}

[[nodiscard]] std::vector<MtpQuarantinedCommand>& MtpQuarantineCommands() noexcept
{
    static auto* commands = new std::vector<MtpQuarantinedCommand>();
    return *commands;
}

void SweepMtpQuarantinedCommands() noexcept
{
    std::lock_guard lock(MtpQuarantineMutex());
    std::erase_if(MtpQuarantineCommands(),
                  [](const MtpQuarantinedCommand& command) noexcept
    {
        std::lock_guard statusLock(command.status->mutex);
        return command.status->completed;
    });
}

void QueueBackendCancel(std::shared_ptr<IMtpBackend> backend) noexcept
{
    if (! backend)
    {
        return;
    }

    auto request             = std::make_unique<MtpBackendCancelRequest>();
    request->backend         = std::move(backend);
    request->moduleKeepAlive = AcquireModuleReferenceFromAddress(&kFileSystemMtpModuleAnchor);
    if (! request->moduleKeepAlive)
    {
        request->backend->RequestCancel();
        request->backend.reset();
        Debug::Error(L"FileSystemMtp: failed to pin the module for an asynchronous backend cancel request.");
        return;
    }

    static_cast<void>(MtpPendingCancelRequests().fetch_add(1u, std::memory_order_acq_rel));
    if (! SubmitOwnedThreadpoolCallbackWithInstance(request))
    {
        const DWORD submitError = GetLastError();
        static_cast<void>(MtpPendingCancelRequests().fetch_sub(1u, std::memory_order_acq_rel));
        request->backend->RequestCancel();
        request->backend.reset();

        // A failed submission is executing inside this DLL. Keep the extra
        // reference until process exit instead of releasing the module while
        // the failing path can still return through plugin code.
        static_cast<void>(request->moduleKeepAlive.release());
        static std::atomic_bool loggedSubmitFailure{false};
        if (! loggedSubmitFailure.exchange(true, std::memory_order_acq_rel))
        {
            Debug::Error(L"FileSystemMtp: failed to queue a backend cancel request (error {}). The module pin is retained until process exit.", submitError);
        }
    }
}
} // namespace

namespace FileSystemMtpInternal
{
HRESULT CheckMtpBackendSession() noexcept
{
    return CheckBackendSession();
}

namespace
{
struct MtpDetachedBackendWorker
{
    MtpDetachedBackendWorker()  = default;
    ~MtpDetachedBackendWorker() = default;

    MtpDetachedBackendWorker(const MtpDetachedBackendWorker&)                = delete;
    MtpDetachedBackendWorker(MtpDetachedBackendWorker&&) noexcept            = default;
    MtpDetachedBackendWorker& operator=(const MtpDetachedBackendWorker&)     = delete;
    MtpDetachedBackendWorker& operator=(MtpDetachedBackendWorker&&) noexcept = default;

    std::jthread worker;
    std::shared_ptr<MtpBackendCommandStatus> exitStatus;
};
} // namespace

#if defined(ENABLE_TESTS)
bool RunOverwriteJournalGenerationSelfTest() noexcept
{
    constexpr std::wstring_view identity = L"firebreak-journal-generation-selftest";
    {
        std::lock_guard lock(g_overwriteJournalAbsentMutex);
        g_overwriteJournalCacheStates.erase(OverwriteJournalCacheIdentity(identity));
    }

    const OverwriteJournalCacheState observedAbsent = CaptureOverwriteJournalCacheState(identity);
    const uint64_t writeGeneration                  = BeginOverwriteJournalWrite(identity);
    const bool staleMarkAccepted                    = MarkOverwriteJournalAbsent(identity, observedAbsent.generation);
    const OverwriteJournalCacheState afterWrite     = CaptureOverwriteJournalCacheState(identity);
    return ! staleMarkAccepted && writeGeneration == observedAbsent.generation + 1u && afterWrite.generation == writeGeneration && ! afterWrite.absent;
}

uint64_t ResetOverwriteJournalProbeCountForSelfTest() noexcept
{
    {
        std::lock_guard lock(g_overwriteJournalAbsentMutex);
        g_overwriteJournalCacheStates.clear();
    }
    return g_overwriteJournalFilesystemProbes.exchange(0u, std::memory_order_acq_rel);
}

uint64_t GetOverwriteJournalProbeCountForSelfTest() noexcept
{
    return g_overwriteJournalFilesystemProbes.load(std::memory_order_acquire);
}

void NotifyOverwriteJournalInjectedForSelfTest(std::wstring_view deviceIdentity) noexcept
{
    // Selftests inject retained journal files directly to reproduce crash windows. Mirror
    // the generation invalidation performed by production journal writers so the absent
    // cache cannot hide that externally staged fixture.
    static_cast<void>(BeginOverwriteJournalWrite(deviceIdentity));
}

HRESULT RunJournalAtomicWriteContractForSelfTest(const std::filesystem::path& directoryPath, unsigned int& outPassed, unsigned int& outFailed) noexcept
{
    outPassed         = 0u;
    outFailed         = 0u;
    const auto record = [&](bool condition) noexcept
    {
        if (condition)
        {
            ++outPassed;
        }
        else
        {
            ++outFailed;
        }
    };

    std::error_code ec;
    if (directoryPath.empty() || ! std::filesystem::exists(directoryPath, ec) || ec)
    {
        return E_INVALIDARG;
    }

    const std::filesystem::path target         = directoryPath / L"mtp-journal.json";
    const std::filesystem::path foreignSibling = directoryPath / L"mtp-journal.json.tmp";
    const auto hasOwnedTempSibling             = [&]() noexcept
    {
        std::error_code iterEc;
        for (std::filesystem::directory_iterator it(directoryPath, iterEc), end; ! iterEc && it != end; it.increment(iterEc))
        {
            if (it->path().filename().wstring().starts_with(L".mtp-journal-"))
            {
                return true;
            }
        }
        return false;
    };

    {
        wil::unique_hfile foreign(CreateFileW(foreignSibling.c_str(), GENERIC_WRITE, FILE_SHARE_READ, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr));
        record(static_cast<bool>(foreign) && SUCCEEDED(Common::HandleIo::WriteAll(foreign.get(), "foreign-tmp", 11u)));
    }

    // 1. Atomic write succeeds, reads back, and leaves pre-existing <target>.tmp untouched.
    std::string readBack;
    record(SUCCEEDED(WriteUtf8FileAtomic(target.native(), R"json({"v":1})json")) && SUCCEEDED(ReadUtf8File(target.native(), readBack)) &&
           readBack == R"json({"v":1})json" && SUCCEEDED(ReadUtf8File(foreignSibling.native(), readBack)) && readBack == "foreign-tmp" &&
           ! hasOwnedTempSibling());

    // 2. Write, flush, and publish failures preserve previous valid journal and foreign .tmp sibling.
    Common::Files::Testing::FailNextLocalFileTransactionWrite(HRESULT_FROM_WIN32(ERROR_WRITE_FAULT));
    record(WriteUtf8FileAtomic(target.native(), R"json({"v":2})json") == HRESULT_FROM_WIN32(ERROR_WRITE_FAULT) &&
           SUCCEEDED(ReadUtf8File(target.native(), readBack)) && readBack == R"json({"v":1})json" && ! hasOwnedTempSibling());

    Common::Files::Testing::FailNextLocalFileTransactionFlush(HRESULT_FROM_WIN32(ERROR_IO_DEVICE));
    record(WriteUtf8FileAtomic(target.native(), R"json({"v":3})json") == HRESULT_FROM_WIN32(ERROR_IO_DEVICE) &&
           SUCCEEDED(ReadUtf8File(target.native(), readBack)) && readBack == R"json({"v":1})json" && ! hasOwnedTempSibling());

    Common::Files::Testing::FailNextLocalFileTransactionPublish(HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION));
    record(WriteUtf8FileAtomic(target.native(), R"json({"v":4})json") == HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION) &&
           SUCCEEDED(ReadUtf8File(target.native(), readBack)) && readBack == R"json({"v":1})json" &&
           SUCCEEDED(ReadUtf8File(foreignSibling.native(), readBack)) && readBack == "foreign-tmp" && ! hasOwnedTempSibling());

    return outFailed == 0u ? S_OK : S_FALSE;
}
#endif

class MtpBackendCommandQueue final
{
public:
    explicit MtpBackendCommandQueue(std::shared_ptr<IMtpBackend> backend) noexcept : _state(std::make_shared<State>(std::move(backend)))
    {
        try
        {
            _worker = std::jthread([state = _state]() noexcept { WorkerMain(std::move(state)); });
        }
        // Thread creation is an ABI-boundary failure: surface it as a command error instead of terminating this noexcept constructor.
        catch (const std::system_error& error)
        {
            _startHr          = HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_MEMORY);
            _state->accepting = false;
            _state->failureHr = _startHr;
            Debug::Error(L"FileSystemMtp: failed to start the backend command worker: {}", Utf16FromUtf8(error.what()));
        }
    }

    ~MtpBackendCommandQueue()
    {
        StopAndCancelPending(HRESULT_FROM_WIN32(ERROR_OPERATION_ABORTED));
        if (_worker.joinable())
        {
            _worker.join();
        }
    }

    MtpBackendCommandQueue(const MtpBackendCommandQueue&)            = delete;
    MtpBackendCommandQueue(MtpBackendCommandQueue&&)                 = delete;
    MtpBackendCommandQueue& operator=(const MtpBackendCommandQueue&) = delete;
    MtpBackendCommandQueue& operator=(MtpBackendCommandQueue&&)      = delete;

    [[nodiscard]] HRESULT StartResult() const noexcept
    {
        return _startHr;
    }

    [[nodiscard]] std::shared_ptr<MtpBackendCommandStatus> Submit(std::function<HRESULT(IMtpBackend&)> command,
                                                                  std::wstring recoveryDeviceIdentity,
                                                                  MtpBackendCommandKind kind) noexcept
    {
        auto status = std::make_shared<MtpBackendCommandStatus>();
        if (! command)
        {
            CompleteMtpBackendCommandStatus(status, E_INVALIDARG);
            return status;
        }

        {
            std::lock_guard lock(_state->mutex);
            if (! _state->accepting)
            {
                CompleteMtpBackendCommandStatus(status, _state->failureHr);
                return status;
            }

            _state->queue.push_back(QueuedCommand{
                .command                = std::move(command),
                .recoveryDeviceIdentity = std::move(recoveryDeviceIdentity),
                .kind                   = kind,
                .status                 = status,
            });
        }
        _state->cv.notify_one();
        return status;
    }

    void StopAndCancelPending(HRESULT pendingHr) noexcept
    {
        std::deque<QueuedCommand> pending;
        {
            std::lock_guard lock(_state->mutex);
            _state->accepting = false;
            _state->stop      = true;
            _state->sessionStop.request_stop();
            pending.swap(_state->queue);
        }

        for (const QueuedCommand& command : pending)
        {
            CompleteMtpBackendCommandStatus(command.status, pendingHr);
        }
        _state->cv.notify_all();
    }

    [[nodiscard]] MtpDetachedBackendWorker DetachForQuarantine(HRESULT pendingHr) noexcept
    {
        auto exitStatus = std::make_shared<MtpBackendCommandStatus>();
        std::deque<QueuedCommand> pending;
        {
            std::lock_guard lock(_state->mutex);
            _state->accepting = false;
            _state->stop      = true;
            _state->sessionStop.request_stop();
            _state->exitStatus = exitStatus;
            pending.swap(_state->queue);
        }

        for (const QueuedCommand& command : pending)
        {
            CompleteMtpBackendCommandStatus(command.status, pendingHr);
        }
        _state->cv.notify_all();

        MtpDetachedBackendWorker detached;
        detached.worker     = std::move(_worker);
        detached.exitStatus = std::move(exitStatus);
        return detached;
    }

private:
    struct QueuedCommand
    {
        std::function<HRESULT(IMtpBackend&)> command;
        std::wstring recoveryDeviceIdentity;
        MtpBackendCommandKind kind = MtpBackendCommandKind::ReadOnly;
        std::shared_ptr<MtpBackendCommandStatus> status;
    };

    struct State
    {
        explicit State(std::shared_ptr<IMtpBackend> stateBackend) noexcept : backend(std::move(stateBackend))
        {
        }

        State(const State&)            = delete;
        State(State&&)                 = delete;
        State& operator=(const State&) = delete;
        State& operator=(State&&)      = delete;

        std::shared_ptr<IMtpBackend> backend;
        std::mutex mutex;
        std::condition_variable cv;
        std::stop_source sessionStop;
        std::deque<QueuedCommand> queue;
        std::shared_ptr<MtpBackendCommandStatus> exitStatus;
        bool accepting    = true;
        bool stop         = false;
        HRESULT failureHr = HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED);
    };

    static void WorkerMain(std::shared_ptr<State> state) noexcept
    {
        g_currentBackendSession = state->sessionStop.get_token();
        const HRESULT coinitHr  = CoInitializeEx(nullptr, COINIT_MULTITHREADED);
        if (FAILED(coinitHr))
        {
            std::deque<QueuedCommand> pending;
            std::shared_ptr<MtpBackendCommandStatus> exitStatus;
            {
                std::lock_guard lock(state->mutex);
                state->accepting = false;
                state->stop      = true;
                state->failureHr = coinitHr;
                pending.swap(state->queue);
                exitStatus = state->exitStatus;
            }
            for (const QueuedCommand& queued : pending)
            {
                CompleteMtpBackendCommandStatus(queued.status, coinitHr);
            }
            Debug::Error(L"FileSystemMtp: backend worker MTA initialization failed (hr=0x{:08X}).", static_cast<unsigned long>(coinitHr));
            CompleteMtpBackendCommandStatus(exitStatus, coinitHr);
            return;
        }
        [[maybe_unused]] const wil::unique_couninitialize_call coUninit;

        for (;;)
        {
            QueuedCommand queued;
            {
                std::unique_lock lock(state->mutex);
                state->cv.wait(lock, [&]() noexcept { return state->stop || ! state->queue.empty(); });
                if (state->queue.empty())
                {
                    if (state->stop)
                    {
                        break;
                    }
                    continue;
                }

                queued = std::move(state->queue.front());
                state->queue.pop_front();
            }

            HRESULT hr = E_FAIL;
            if (! state->backend)
            {
                hr = E_FAIL;
            }
            else
            {
                bool ownsJournalTurn          = false;
                const auto releaseJournalTurn = [&]() noexcept
                {
                    if (ownsJournalTurn)
                    {
                        std::lock_guard lock(g_activeJournalDevicesMutex);
                        g_activeJournalDevices.erase(queued.recoveryDeviceIdentity);
                        ownsJournalTurn = false;
                    }
                };
                const auto release = wil::scope_exit([&]() noexcept { releaseJournalTurn(); });
                if (! queued.recoveryDeviceIdentity.empty() &&
                    (queued.kind == MtpBackendCommandKind::Mutating || ! CaptureOverwriteJournalCacheState(queued.recoveryDeviceIdentity).absent))
                {
                    {
                        std::lock_guard lock(g_activeJournalDevicesMutex);
                        ownsJournalTurn = g_activeJournalDevices.insert(queued.recoveryDeviceIdentity).second;
                    }
                    hr = HRESULT_FROM_WIN32(ERROR_BUSY);
                    if (ownsJournalTurn)
                    {
                        const OverwriteJournalContext recoveryContext{
                            .failWrites      = false,
                            .mutatingCommand = queued.kind == MtpBackendCommandKind::Mutating,
                            .deviceIdentity  = queued.recoveryDeviceIdentity,
                        };
                        hr = ReplayOverwriteJournal(*state->backend, recoveryContext);
                    }
                }
                else
                {
                    hr = S_OK;
                }

                if (queued.kind == MtpBackendCommandKind::ReadOnly)
                    releaseJournalTurn();
                if (SUCCEEDED(hr))
                    hr = CheckBackendSession();
                if (SUCCEEDED(hr))
                {
                    hr = queued.command(*state->backend);
                }
            }

            CompleteMtpBackendCommandStatus(queued.status, hr);
        }

        std::shared_ptr<MtpBackendCommandStatus> exitStatus;
        {
            std::lock_guard lock(state->mutex);
            exitStatus = state->exitStatus;
        }
        CompleteMtpBackendCommandStatus(exitStatus, S_OK);
    }

    std::shared_ptr<State> _state;
    std::jthread _worker;
    HRESULT _startHr = S_OK;
};
} // namespace FileSystemMtpInternal

class MtpBackendReader final : public IFileReader
{
public:
    struct ReusableRequestState final
    {
        explicit ReusableRequestState(size_t bufferBytes) : scratch(bufferBytes)
        {
        }

        std::vector<std::byte> scratch;
        uint64_t scalar           = 0u;
        unsigned long transferred = 0u;
    };

    MtpBackendReader(FileSystemMtp* owner,
                     std::shared_ptr<IMtpBackendFileReader> backendReader,
                     uint64_t backendGeneration,
                     std::shared_ptr<ReusableRequestState> requestState) noexcept
        : _owner(owner),
          _backendReader(std::move(backendReader)),
          _backendGeneration(backendGeneration),
          _requestState(std::move(requestState))
    {
    }

    MtpBackendReader(const MtpBackendReader&)            = delete;
    MtpBackendReader(MtpBackendReader&&)                 = delete;
    MtpBackendReader& operator=(const MtpBackendReader&) = delete;
    MtpBackendReader& operator=(MtpBackendReader&&)      = delete;

    ~MtpBackendReader() = default;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (! ppvObject)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileReader))
        {
            *ppvObject = static_cast<IFileReader*>(this);
            AddRef();
            return S_OK;
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (result == 0)
        {
            delete this;
        }
        return result;
    }

    HRESULT STDMETHODCALLTYPE GetSize(uint64_t* sizeBytes) noexcept override
    {
        if (! sizeBytes)
        {
            return E_POINTER;
        }
        *sizeBytes = 0;
        if (! _owner || ! _backendReader)
        {
            return E_FAIL;
        }

        std::scoped_lock lock(_commandMutex);
        if (FAILED(_terminalHr) || ! _requestState)
        {
            return FAILED(_terminalHr) ? _terminalHr : E_OUTOFMEMORY;
        }
        _requestState->scalar                                      = 0u;
        const std::shared_ptr<IMtpBackendFileReader> backendReader = _backendReader;
        const std::shared_ptr<ReusableRequestState> requestState   = _requestState;
        const HRESULT hr                                           = _owner->RunBackendCommand([backendReader, requestState](IMtpBackend&) noexcept {
            return backendReader->GetSize(requestState->scalar);
        }, {}, MtpBackendCommandKind::ReadOnly, _backendGeneration);
        if (FAILED(hr))
        {
            if (hr == HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED))
            {
                _terminalHr = hr;
            }
            return hr;
        }

        *sizeBytes = requestState->scalar;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Seek(__int64 offset, unsigned long origin, uint64_t* newPosition) noexcept override
    {
        if (! newPosition)
        {
            return E_POINTER;
        }
        *newPosition = 0;
        if (! _owner || ! _backendReader)
        {
            return E_FAIL;
        }

        std::scoped_lock lock(_commandMutex);
        if (FAILED(_terminalHr) || ! _requestState)
        {
            return FAILED(_terminalHr) ? _terminalHr : E_OUTOFMEMORY;
        }
        _requestState->scalar                                      = 0u;
        const std::shared_ptr<IMtpBackendFileReader> backendReader = _backendReader;
        const std::shared_ptr<ReusableRequestState> requestState   = _requestState;
        const HRESULT hr = _owner->RunBackendCommand([backendReader, offset, origin, requestState](IMtpBackend&) noexcept {
            return backendReader->Seek(offset, origin, requestState->scalar);
        }, {}, MtpBackendCommandKind::ReadOnly, _backendGeneration);
        if (FAILED(hr))
        {
            if (hr == HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED))
            {
                _terminalHr = hr;
            }
            return hr;
        }

        *newPosition = requestState->scalar;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Read(void* buffer, unsigned long bytesToRead, unsigned long* bytesRead) noexcept override
    {
        if (! bytesRead)
        {
            return E_POINTER;
        }
        *bytesRead = 0;
        if (bytesToRead == 0u)
        {
            return S_OK;
        }
        if (! buffer)
        {
            return E_POINTER;
        }
        if (! _owner || ! _backendReader)
        {
            return E_FAIL;
        }

        std::scoped_lock lock(_commandMutex);
        if (FAILED(_terminalHr) || ! _requestState || _requestState->scratch.empty())
        {
            return FAILED(_terminalHr) ? _terminalHr : E_OUTOFMEMORY;
        }

        const std::shared_ptr<IMtpBackendFileReader> backendReader = _backendReader;
        const std::shared_ptr<ReusableRequestState> requestState   = _requestState;
        auto* output                                               = static_cast<std::byte*>(buffer);
        unsigned long totalRead                                    = 0u;
        while (totalRead < bytesToRead)
        {
            const unsigned long requested = static_cast<unsigned long>((std::min)(static_cast<size_t>(bytesToRead - totalRead), requestState->scratch.size()));
            requestState->transferred     = 0u;
            const HRESULT hr              = _owner->RunBackendCommand([backendReader, requestState, requested](IMtpBackend&) noexcept {
                return backendReader->Read(std::span<std::byte>(requestState->scratch), requested, requestState->transferred);
            }, {}, MtpBackendCommandKind::ReadOnly, _backendGeneration);
            if (FAILED(hr))
            {
                if (hr == HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED))
                {
                    _terminalHr = hr;
                }
                return hr;
            }
            if (requestState->transferred > requested)
            {
                _terminalHr = HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                return _terminalHr;
            }
            if (requestState->transferred == 0u)
            {
                break;
            }
            std::memcpy(output + totalRead, requestState->scratch.data(), requestState->transferred);
            totalRead += requestState->transferred;
        }

        *bytesRead = totalRead;
        return S_OK;
    }

private:
    std::atomic_ulong _refCount{1};
    wil::com_ptr<FileSystemMtp> _owner;
    std::shared_ptr<IMtpBackendFileReader> _backendReader;
    uint64_t _backendGeneration = 0u;
    std::shared_ptr<ReusableRequestState> _requestState;
    std::mutex _commandMutex;
    HRESULT _terminalHr = S_OK;
};

FileSystemMtp::FileSystemMtp(IHost* host) noexcept : FileSystemMtp(host, CreateWpdMtpBackend())
{
}

FileSystemMtp::FileSystemMtp(IHost* host, std::unique_ptr<IMtpBackend> backend) noexcept
{
    _backend = std::shared_ptr<IMtpBackend>(std::move(backend));
    if (! _backend)
    {
        _backend = CreateWpdMtpBackend();
    }
    static_cast<void>(CreateBackendWorkerLocked());

    _settings.readOnly = _backend ? _backend->GetInfo().readOnly : true;

    _metaData = {
        .id          = kPluginId,
        .shortId     = kPluginShortId,
        .name        = LocalizedPluginName(),
        .description = LocalizedPluginDescription(),
        .author      = kPluginAuthor,
        .version     = kPluginVersion,
    };

    _driveDisplayName = L"MTP";
    _driveFileSystem  = LocalizedFileSystemName();

    if (host)
    {
        static_cast<void>(host->QueryInterface(__uuidof(IHostConnections), _hostConnections.put_void()));
    }
}

void FileSystemMtp::AbandonBackendSessionLocked(const std::shared_ptr<IMtpBackend>& abandonedBackend) noexcept
{
    ++_backendGeneration;
    if (abandonedBackend && _backend == abandonedBackend && abandonedBackend->GetInfo().liveWpd)
    {
        _backend = CreateWpdMtpBackend();
    }
}

HRESULT FileSystemMtp::CreateBackendWorkerLocked() noexcept
{
    _backendWorker.reset();
    if (! _backend)
    {
        _backendWorkerCreationHr = E_FAIL;
        return _backendWorkerCreationHr;
    }

    auto worker              = std::make_shared<MtpBackendCommandQueue>(_backend);
    _backendWorkerCreationHr = worker->StartResult();
    if (FAILED(_backendWorkerCreationHr))
    {
        return _backendWorkerCreationHr;
    }
    _backendWorker = std::move(worker);
    return S_OK;
}

FileSystemMtp::~FileSystemMtp() = default;

std::wstring FileSystemMtp::OverwriteJournalIdentityForPath(std::wstring_view normalizedPath) const noexcept
{
    Settings settings;
    {
        std::lock_guard lock(_stateMutex);
        settings = _settings;
    }

    return OverwriteJournalDeviceIdentity(settings.connectionDevicePuid, settings.connectionHost, normalizedPath);
}

HRESULT FileSystemMtp::RunBackendCommand(std::function<HRESULT(IMtpBackend&)> command,
                                         std::wstring recoveryDeviceIdentity,
                                         MtpBackendCommandKind kind,
                                         uint64_t requiredBackendGeneration) noexcept
{
    if (! command)
    {
        return E_INVALIDARG;
    }

    std::shared_ptr<IMtpBackend> backend;
    std::shared_ptr<MtpBackendCommandQueue> backendWorker;
    uint32_t timeoutMs = 0;
    {
        std::lock_guard lock(_stateMutex);
        if (_disconnected)
        {
            return HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED);
        }
        if (requiredBackendGeneration != 0u && requiredBackendGeneration != _backendGeneration)
        {
            return HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED);
        }

        backend       = _backend;
        backendWorker = _backendWorker;
        timeoutMs     = _settings.commandTimeoutMs;
    }

    if (! backend || ! backendWorker)
    {
        return FAILED(_backendWorkerCreationHr) ? _backendWorkerCreationHr : E_FAIL;
    }

    auto status = backendWorker->Submit(std::move(command), std::move(recoveryDeviceIdentity), kind);

    {
        std::unique_lock statusLock(status->mutex);
        if (status->cv.wait_for(statusLock, std::chrono::milliseconds(timeoutMs), [&]() noexcept { return status->completed; }))
        {
            const HRESULT hr = status->hr;
            return hr;
        }
    }

    MtpDetachedBackendWorker detachedWorker;
    {
        std::lock_guard lock(_stateMutex);
        if (_backendWorker == backendWorker)
        {
            _disconnected  = true;
            detachedWorker = backendWorker->DetachForQuarantine(HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED));
            _backendWorker.reset();
            AbandonBackendSessionLocked(backend);
        }
    }

    constexpr HRESULT timedOutHr = HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED);
    Debug::Perf::EmitValue(L"mtp.device.watchdog_trips", 1u, timedOutHr);
    if (detachedWorker.worker.joinable())
    {
        QueueBackendCancel(backend);
        std::lock_guard lock(MtpQuarantineMutex());
        MtpQuarantineCommands().emplace_back(std::move(detachedWorker.worker), std::move(detachedWorker.exitStatus));
    }

    return timedOutHr;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::QueryInterface(REFIID riid, void** ppvObject) noexcept
{
    if (! ppvObject)
    {
        return E_POINTER;
    }

    if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileSystem))
    {
        *ppvObject = static_cast<IFileSystem*>(this);
    }
    else if (riid == __uuidof(IFileSystemPathCapabilities2))
    {
        *ppvObject = static_cast<IFileSystemPathCapabilities2*>(static_cast<IFileSystem*>(this));
    }
    else if (riid == __uuidof(IFileSystemRouteCapabilities))
    {
        *ppvObject = static_cast<IFileSystemRouteCapabilities*>(static_cast<FileSystemRouteCapabilitiesBase*>(this));
    }
    else if (riid == __uuidof(IFileSystemIO))
    {
        *ppvObject = static_cast<IFileSystemIO*>(this);
    }
    else if (riid == __uuidof(IFileSystemDirectoryOperations))
    {
        *ppvObject = static_cast<IFileSystemDirectoryOperations*>(this);
    }
    else if (riid == __uuidof(IFileSystemAtomicWriter))
    {
        *ppvObject = static_cast<IFileSystemAtomicWriter*>(this);
    }
    else if (riid == __uuidof(IFileSystemDirectFinalCreateWriter))
    {
        *ppvObject = static_cast<IFileSystemDirectFinalCreateWriter*>(this);
    }
    else if (riid == __uuidof(IFileSystemInitialize))
    {
        *ppvObject = static_cast<IFileSystemInitialize*>(this);
    }
    else if (riid == __uuidof(IInformations))
    {
        *ppvObject = static_cast<IInformations*>(this);
    }
    else if (riid == __uuidof(INavigationMenu))
    {
        *ppvObject = static_cast<INavigationMenu*>(this);
    }
    else if (riid == __uuidof(IDriveInfo))
    {
        *ppvObject = static_cast<IDriveInfo*>(this);
    }
    else
    {
        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;
}

ULONG STDMETHODCALLTYPE FileSystemMtp::AddRef() noexcept
{
    return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
}

ULONG STDMETHODCALLTYPE FileSystemMtp::Release() noexcept
{
    const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
    if (result == 0)
    {
        delete this;
    }
    return result;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetMetaData(const PluginMetaData** metaData) noexcept
{
    if (! metaData)
    {
        return E_POINTER;
    }

    *metaData = &_metaData;
    return S_OK;
}

const char* FileSystemMtp::StaticConfigurationSchema() noexcept
{
    return R"json(
{
  "version": 1,
  "title": "MTP",
  "fields": [
    {
      "key": "readOnly",
      "type": "bool",
      "label": "Read only",
      "description": "Open the device without mutation support.",
      "default": true
    },
    {
      "key": "byteVerifyOnOverwrite",
      "type": "option",
      "label": "Overwrite verification",
      "default": "transmitHash",
      "choices": [
        { "label": "Transmit hash", "value": "transmitHash" },
        { "label": "Device re-read", "value": "deviceReread" },
        { "label": "Size only", "value": "sizeOnly" }
      ]
    },
    {
      "key": "commandTimeoutMs",
      "type": "value",
      "label": "Command timeout (ms)",
      "default": 120000,
      "min": 5000,
      "max": 600000
    },
    {
      "key": "enumerationPageSize",
      "type": "value",
      "label": "Enumeration page size",
      "default": 32,
      "min": 1,
      "max": 256
    }
  ]
}
)json";
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetConfigurationSchema(const char** schemaJsonUtf8) noexcept
{
    if (! schemaJsonUtf8)
    {
        return E_POINTER;
    }

    *schemaJsonUtf8 = StaticConfigurationSchema();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::SetConfiguration(const char* configurationJsonUtf8) noexcept
{
    Settings nextSettings;
    bool backendLiveWpd = true;
    {
        std::lock_guard lock(_stateMutex);
        nextSettings   = _settings;
        backendLiveWpd = ! _backend || _backend->GetInfo().liveWpd;
    }
    std::string source                 = configurationJsonUtf8 ? configurationJsonUtf8 : "{}";
    const uint32_t commandTimeoutMinMs = backendLiveWpd ? 5'000u : 25u;

    if (configurationJsonUtf8 && configurationJsonUtf8[0] != '\0')
    {
        yyjson_doc* doc = yyjson_read(configurationJsonUtf8, std::strlen(configurationJsonUtf8), YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM);
        if (! doc)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
        auto freeDoc = wil::scope_exit([&]() noexcept { yyjson_doc_free(doc); });

        yyjson_val* root = yyjson_doc_get_root(doc);
        if (! root || ! yyjson_is_obj(root))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        bool readOnly = nextSettings.readOnly;
        if (TryGetJsonBool(root, "readOnly", readOnly))
        {
            nextSettings.readOnly = readOnly;
        }
        if (! backendLiveWpd)
        {
            static_cast<void>(TryGetJsonBool(root, "failOverwriteJournalWrites", nextSettings.failOverwriteJournalWrites));
        }

        static_cast<void>(TryGetJsonStringWide(root, "host", nextSettings.connectionHost));
        static_cast<void>(TryGetJsonStringWide(root, "initialPath", nextSettings.connectionInitialPath));

        if (yyjson_val* extra = yyjson_obj_get(root, "extra"); extra && yyjson_is_obj(extra))
        {
            if (TryGetJsonBool(extra, "readOnly", readOnly))
            {
                nextSettings.readOnly = readOnly;
            }
            if (! backendLiveWpd)
            {
                static_cast<void>(TryGetJsonBool(extra, "failOverwriteJournalWrites", nextSettings.failOverwriteJournalWrites));
            }
            static_cast<void>(TryGetJsonStringWide(extra, "devicePuid", nextSettings.connectionDevicePuid));
            static_cast<void>(TryGetJsonStringWide(extra, "friendlyName", nextSettings.connectionFriendlyName));
        }

        std::string verifyLevel;
        if (TryGetJsonString(root, "byteVerifyOnOverwrite", verifyLevel))
        {
            nextSettings.byteVerifyOnOverwrite = NormalizeVerifyLevel(std::move(verifyLevel));
        }
        if (yyjson_val* extra = yyjson_obj_get(root, "extra"); extra && yyjson_is_obj(extra) && TryGetJsonString(extra, "byteVerifyOnOverwrite", verifyLevel))
        {
            nextSettings.byteVerifyOnOverwrite = NormalizeVerifyLevel(std::move(verifyLevel));
        }

        static_cast<void>(TryGetJsonUInt32(root, "commandTimeoutMs", commandTimeoutMinMs, 600'000u, nextSettings.commandTimeoutMs));
        static_cast<void>(TryGetJsonUInt32(root, "enumerationPageSize", 1u, 256u, nextSettings.enumerationPageSize));
        if (yyjson_val* extra = yyjson_obj_get(root, "extra"); extra && yyjson_is_obj(extra))
        {
            static_cast<void>(TryGetJsonUInt32(extra, "commandTimeoutMs", commandTimeoutMinMs, 600'000u, nextSettings.commandTimeoutMs));
            static_cast<void>(TryGetJsonUInt32(extra, "enumerationPageSize", 1u, 256u, nextSettings.enumerationPageSize));
        }
    }

    {
        std::lock_guard lock(_stateMutex);
        _settings            = std::move(nextSettings);
        _configurationSource = std::move(source);
    }
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetConfiguration(const char** configurationJsonUtf8) noexcept
{
    if (! configurationJsonUtf8)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_jsonMutex);
    *configurationJsonUtf8 = StoreJson(_configurationJson, BuildConfigurationJson());
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::SomethingToSave(BOOL* pSomethingToSave) noexcept
{
    if (! pSomethingToSave)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_stateMutex);
    *pSomethingToSave = (! _configurationSource.empty() && _configurationSource != "{}") ? TRUE : FALSE;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::Initialize(const wchar_t* rootPath, const char* optionsJsonUtf8) noexcept
{
    if (optionsJsonUtf8 && optionsJsonUtf8[0] != '\0')
    {
        const HRESULT hr = SetConfiguration(optionsJsonUtf8);
        if (FAILED(hr))
        {
            return hr;
        }
    }

    std::lock_guard lock(_stateMutex);
    const std::wstring normalizedRoot = NormalizeMtpPath(rootPath ? rootPath : L"/");
    if (IsConnectionRootPath(normalizedRoot) && ! _settings.connectionHost.empty())
    {
        const std::wstring deviceRoot = DeviceRootFromConnectionSettings(_settings.connectionHost, _settings.connectionFriendlyName);
        _rootPath                     = JoinRootAndChildPath(
            deviceRoot, _settings.connectionInitialPath.empty() ? std::wstring_view(L"/") : std::wstring_view(_settings.connectionInitialPath));
        if (_backend)
        {
            _backend->SetConnectionDevice(MtpDeviceRootComponent(_settings.connectionFriendlyName), _settings.connectionHost);
        }
    }
    else
    {
        _rootPath = normalizedRoot;
    }
    if (! _backendWorker && _backend)
    {
        const HRESULT workerHr = CreateBackendWorkerLocked();
        if (FAILED(workerHr))
        {
            return workerHr;
        }
    }
    _initialized  = true;
    _disconnected = false;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept
{
    if (! ppFilesInformation)
    {
        return E_POINTER;
    }
    *ppFilesInformation = nullptr;

    std::wstring normalized;
    HRESULT hr = NormalizeInputPath(path, normalized);
    if (FAILED(hr))
    {
        return hr;
    }
    hr = CheckConnected();
    if (FAILED(hr))
    {
        return hr;
    }

    Debug::Perf::Scope perf(L"mtp.enum.directory_us");

    auto itemsResult = std::make_shared<std::vector<MtpItem>>();
    {
        const std::wstring commandPath = normalized;
        hr = RunBackendCommand([commandPath, itemsResult](IMtpBackend& backend) noexcept { return backend.EnumerateDirectory(commandPath, *itemsResult); },
                               OverwriteJournalIdentityForPath(commandPath));
    }
    if (FAILED(hr))
    {
        return hr;
    }
    std::vector<MtpItem> items = std::move(*itemsResult);

    std::vector<FilesInformationMtp::Entry> entries;
    entries.reserve(items.size());
    unsigned long index = 0;
    for (const MtpItem& item : items)
    {
        entries.push_back(FilesInformationMtp::Entry{
            .name           = item.name,
            .fileIndex      = index,
            .attributes     = item.attributes,
            .sizeBytes      = item.sizeBytes,
            .creationTime   = item.creationTime,
            .lastAccessTime = item.lastAccessTime,
            .lastWriteTime  = item.lastWriteTime,
            .changeTime     = item.changeTime,
        });
        ++index;
    }

    std::unique_ptr<FilesInformationMtp> info(new (std::nothrow) FilesInformationMtp());
    if (! info)
    {
        return E_OUTOFMEMORY;
    }

    hr = info->BuildFromEntries(std::move(entries));
    if (FAILED(hr))
    {
        return hr;
    }

    *ppFilesInformation = info.release();
    Debug::Perf::EmitValue(L"mtp.enum.objects", static_cast<uint64_t>(items.size()), S_OK);
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept
{
    if (! jsonUtf8)
    {
        return E_POINTER;
    }
    *jsonUtf8 = nullptr;
    if (! path || path[0] == L'\0' || operation < FILESYSTEM_COPY || operation > FILESYSTEM_CREATE_DIRECTORY)
    {
        return E_INVALIDARG;
    }

    std::lock_guard lock(_jsonMutex);
    *jsonUtf8 = StoreJson(_capabilitiesJson, BuildCapabilitiesJson(path));
    return S_OK;
}

HRESULT FileSystemMtp::BuildFileSystemRouteDescriptor(const wchar_t* path, FileSystemOperation operation, FileSystemRouteDescriptor& descriptor) noexcept
{
    static_cast<void>(operation);
    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    Settings settings;
    std::wstring configuredRoot;
    bool backendSupportsWrite = false;
    bool disconnected         = false;
    {
        std::lock_guard lock(_stateMutex);
        settings       = _settings;
        configuredRoot = _rootPath;
        if (_backend)
        {
            backendSupportsWrite = _backend->GetInfo().supportsWrite;
        }
        disconnected = _disconnected;
    }

    const bool read  = ! disconnected;
    const bool write = read && ! settings.readOnly && backendSupportsWrite;
    const std::wstring_view deviceIdentity =
        ! settings.connectionDevicePuid.empty()
            ? std::wstring_view(settings.connectionDevicePuid)
            : (! settings.connectionHost.empty() ? std::wstring_view(settings.connectionHost) : std::wstring_view(L"unconfigured-device"));
    const std::wstring_view storageIdentity = configuredRoot.empty() ? std::wstring_view(path) : std::wstring_view(configuredRoot);

    descriptor                           = {};
    descriptor.providerId                = kPluginId;
    descriptor.pathProfileId             = L"mtp-device-storage";
    descriptor.rootId                    = std::format(L"mtp-storage:{}:{}", deviceIdentity, storageIdentity);
    descriptor.availability              = FILESYSTEM_ROUTE_AVAILABLE;
    descriptor.cancellationRoute         = FILESYSTEM_CANCELLATION_PROVIDER_WATCHDOG;
    descriptor.providerWatchdogTimeoutMs = settings.commandTimeoutMs;
    descriptor.namespaceKind             = FILESYSTEM_NAMESPACE_PROVIDER_VIRTUAL_FOLDER;
    descriptor.componentComparison       = FILESYSTEM_ROUTE_COMPONENT_ORDINAL_CASE_SENSITIVE;
    descriptor.caseOnlyRename            = FILESYSTEM_ROUTE_CASE_ONLY_SUPPORTED;
    descriptor.copyMoveMaxConcurrency    = 1u;
    descriptor.deleteMaxConcurrency      = 1u;
    // The typed record keeps every concurrency bound positive. Recycle remains
    // unavailable through recycleOperation=false, so this bound is never an
    // availability grant.
    descriptor.deleteRecycleBinMaxConcurrency = 1u;
    descriptor.copyOperation                  = write;
    descriptor.moveOperation                  = write;
    descriptor.createDirectoryOperation       = write;
    descriptor.propertiesOperation            = read;
    descriptor.readOperation                  = read;
    descriptor.writeOperation                 = write;
    descriptor.committedSize                  = true;
    descriptor.exportCopyAll                  = true;
    descriptor.importCopyAll                  = write;
    return descriptor.rootId.empty() ? HRESULT_FROM_WIN32(ERROR_INVALID_DATA) : S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetTransferHints(const wchar_t* path,
                                                          FileSystemOperation operationType,
                                                          FileSystemTransferEndpoint endpoint,
                                                          FileSystemTransferHints* hints) noexcept
{
    static_cast<void>(path);
    static_cast<void>(operationType);
    static_cast<void>(endpoint);

    if (! hints)
    {
        return E_POINTER;
    }
    if (hints->sizeBytes != sizeof(FileSystemTransferHints))
    {
        return E_INVALIDARG;
    }

    hints->latencyClass = FILESYSTEM_TRANSFER_LATENCY_CLOUD;
    hints->flags =
        FILESYSTEM_TRANSFER_HINT_PREFERS_LARGE_BUFFERS | FILESYSTEM_TRANSFER_HINT_PREFERS_SEQUENTIAL_IO | FILESYSTEM_TRANSFER_HINT_HIGH_METADATA_COST;
    hints->preferredBufferBytes      = 1024u * 1024u;
    hints->preferredProgressPeriodMs = 250u;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetStorageCharacteristics(const wchar_t* path, FileSystemStorageCharacteristics* characteristics) noexcept
{
    static_cast<void>(path);

    if (! characteristics)
    {
        return E_POINTER;
    }
    if (characteristics->sizeBytes != sizeof(FileSystemStorageCharacteristics))
    {
        return E_INVALIDARG;
    }

    characteristics->storageKind                  = FILESYSTEM_STORAGE_VIRTUAL;
    characteristics->flags                        = FILESYSTEM_STORAGE_FLAG_HIGH_LATENCY | FILESYSTEM_STORAGE_FLAG_PREFERS_SEQUENTIAL_IO;
    characteristics->queueDepthHint               = 1;
    characteristics->preferredCopyMoveConcurrency = 1;
    characteristics->preferredDeleteConcurrency   = 1;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetAttributes(const wchar_t* path, unsigned long* fileAttributes) noexcept
{
    if (! fileAttributes)
    {
        return E_POINTER;
    }

    std::wstring normalized;
    HRESULT hr = NormalizeInputPath(path, normalized);
    if (FAILED(hr))
    {
        return hr;
    }
    hr = CheckConnected();
    if (FAILED(hr))
    {
        return hr;
    }

    auto attributesResult          = std::make_shared<unsigned long>(0);
    const std::wstring commandPath = normalized;
    hr = RunBackendCommand([commandPath, attributesResult](IMtpBackend& backend) noexcept { return backend.GetAttributes(commandPath, *attributesResult); },
                           OverwriteJournalIdentityForPath(commandPath));
    if (FAILED(hr))
    {
        return hr;
    }

    *fileAttributes = *attributesResult;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::CreateFileReader(const wchar_t* path, IFileReader** reader) noexcept
{
    if (! reader)
    {
        return E_POINTER;
    }
    *reader = nullptr;

    std::wstring normalized;
    HRESULT hr = NormalizeInputPath(path, normalized);
    if (FAILED(hr))
    {
        return hr;
    }
    hr = CheckConnected();
    if (FAILED(hr))
    {
        return hr;
    }

    uint64_t backendGeneration = 0u;
    {
        std::lock_guard lock(_stateMutex);
        backendGeneration = _backendGeneration;
    }
    auto backendReaderResult = std::make_shared<std::shared_ptr<IMtpBackendFileReader>>();
    {
        const std::wstring commandPath = normalized;
        hr                             = RunBackendCommand([commandPath, backendReaderResult](IMtpBackend& backend) noexcept {
            return backend.CreateFileReader(commandPath, *backendReaderResult);
        }, OverwriteJournalIdentityForPath(commandPath));
    }
    if (FAILED(hr))
    {
        return hr;
    }
    if (! *backendReaderResult)
    {
        return E_FAIL;
    }

    constexpr size_t kMtpReaderScratchBytes = 8u * 1024u * 1024u;
    auto requestState                       = std::make_shared<MtpBackendReader::ReusableRequestState>(kMtpReaderScratchBytes);
    Debug::Perf::EmitValue(L"mtp.reader.reusable_request_bytes", kMtpReaderScratchBytes, S_OK);
    auto* instance = new (std::nothrow) MtpBackendReader(this, *backendReaderResult, backendGeneration, std::move(requestState));
    if (! instance)
    {
        return E_OUTOFMEMORY;
    }

    *reader = instance;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::CreateFileWriter(const wchar_t* path, FileSystemFlags flags, IFileWriter** writer) noexcept
{
    if (! writer)
    {
        return E_POINTER;
    }
    *writer = nullptr;

    HRESULT hr = CheckMutationAllowed();
    if (FAILED(hr))
    {
        return hr;
    }

    std::wstring normalized;
    hr = NormalizeInputPath(path, normalized);
    if (FAILED(hr))
    {
        return hr;
    }

    wil::unique_hfile stagingFile;
    hr = Common::Files::CreateDeleteOnCloseTemporaryFile({.prefix = L"mtp"}, stagingFile);
    if (FAILED(hr))
    {
        return hr;
    }

    auto* instance = new (std::nothrow) MtpBufferedWriter(this, std::move(normalized), flags, std::move(stagingFile));
    if (! instance)
    {
        return E_OUTOFMEMORY;
    }

    *writer = instance;
    return S_OK;
}

// R3-1 / C9: only the guarded overwrite temp-sibling swap is atomic-final. New files use the
// separately advertised direct-final create route below.
HRESULT STDMETHODCALLTYPE FileSystemMtp::SupportsAtomicWriterCommit(const wchar_t* path, FileSystemFlags flags, BOOL* supported) noexcept
{
    if (! supported)
    {
        return E_POINTER;
    }
    *supported = FALSE;
    if (! path)
    {
        return E_POINTER;
    }
    const bool overwrite = (flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) != 0;
    if (! overwrite)
    {
        return S_OK;
    }
    if (FAILED(CheckMutationAllowed()) || CreatedObjectPuidUnsupported())
    {
        return S_OK;
    }
    std::wstring normalized;
    if (FAILED(NormalizeInputPath(path, normalized)) || normalized == L"/")
    {
        return S_OK;
    }
    *supported = TRUE;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::SupportsDirectFinalCreate(const wchar_t* path, FileSystemFlags flags, BOOL* supported) noexcept
{
    if (! supported)
    {
        return E_POINTER;
    }
    *supported = FALSE;
    if (! path)
    {
        return E_POINTER;
    }
    constexpr uint32_t kDestructiveGrantFlags = FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY;
    if ((static_cast<uint32_t>(flags) & kDestructiveGrantFlags) != 0u || FAILED(CheckMutationAllowed()))
    {
        return S_OK;
    }
    std::wstring normalized;
    if (FAILED(NormalizeInputPath(path, normalized)) || normalized == L"/")
    {
        return S_OK;
    }
    *supported = TRUE;
    return S_OK;
}

// C9: resolve the occupant the host showed the user, live and never from the path cache, and return
// its persistent ID. A name that is gone, a directory, a changed last-write time, or an object without
// a persistent ID cannot be replaced conditionally.
HRESULT FileSystemMtp::ResolveReplaceOccupant(std::wstring_view normalizedPath, const FileSystemBasicInformation& expected, std::wstring& persistentId) noexcept
{
    persistentId.clear();
    HRESULT hr = CheckMutationAllowed();
    if (FAILED(hr))
    {
        return hr;
    }
    if (CreatedObjectPuidUnsupported())
    {
        constexpr HRESULT blockedHr = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        Debug::Perf::EmitValue(L"mtp.overwrite.temp_puid_policy_blocked", 1u, blockedHr);
        return blockedHr;
    }
    Settings settings;
    {
        std::lock_guard lock(_stateMutex);
        settings = _settings;
    }
    const std::wstring commandPath(normalizedPath);
    const std::wstring deviceIdentity   = OverwriteJournalDeviceIdentity(settings.connectionDevicePuid, settings.connectionHost, commandPath);
    const __int64 expectedLastWriteTime = expected.lastWriteTime;
    auto resolved                       = std::make_shared<std::wstring>();
    hr                                  = RunBackendCommand(
        [commandPath, expectedLastWriteTime, resolved](IMtpBackend& backend) noexcept
    {
        // R0c-OR2: the occupant is resolved live, never from a path cache.
        backend.RefreshPathOccupancy(commandPath);
        unsigned long attributes = 0;
        HRESULT commandHr        = backend.GetAttributes(commandPath, attributes);
        if (commandHr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || commandHr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND))
        {
            // The occupant the user agreed to replace is gone: the decision no longer applies.
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
        if (FAILED(commandHr))
        {
            return commandHr;
        }
        if ((attributes & FILE_ATTRIBUTE_DIRECTORY) != 0)
        {
            return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
        }
        if (expectedLastWriteTime != 0)
        {
            FileSystemBasicInformation live{};
            live.sizeBytes = sizeof(live);
            commandHr      = backend.GetBasicInformation(commandPath, live);
            if (SUCCEEDED(commandHr) && live.lastWriteTime != 0 && live.lastWriteTime != expectedLastWriteTime)
            {
                return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
            }
        }
        std::wstring livePersistentId;
        commandHr = ReadPersistentIdFromItemProperties(backend, commandPath, livePersistentId);
        if (FAILED(commandHr))
        {
            Debug::Perf::EmitValue(L"mtp.overwrite.destination_puid_missing", 1u, commandHr);
            return commandHr;
        }
        *resolved = std::move(livePersistentId);
        return S_OK;
    },
        deviceIdentity,
        MtpBackendCommandKind::ReadOnly);
    if (FAILED(hr))
    {
        return hr;
    }
    persistentId = std::move(*resolved);
    return S_OK;
}

HRESULT FileSystemMtp::CommitFileWriter(std::wstring_view normalizedPath,
                                        FileSystemFlags flags,
                                        HANDLE stagingFile,
                                        uint64_t sizeBytes,
                                        uint64_t transmitHash,
                                        std::wstring decidedDestinationPersistentId,
                                        std::shared_ptr<void> payloadOwner) noexcept
{
    HRESULT hr = CheckMutationAllowed();
    if (FAILED(hr))
    {
        return hr;
    }

    Settings settings;
    {
        std::lock_guard lock(_stateMutex);
        settings = _settings;
    }

    const bool allowOverwrite = (flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) != 0;
    Debug::Perf::EmitValue(L"mtp.writer.stage_bytes", sizeBytes, S_OK);

    const std::wstring commandPath(normalizedPath);
    if (! payloadOwner || stagingFile == nullptr || stagingFile == INVALID_HANDLE_VALUE)
    {
        return E_INVALIDARG;
    }
    const std::string verifyLevel           = settings.byteVerifyOnOverwrite;
    const bool createdObjectPuidUnsupported = CreatedObjectPuidUnsupported();
    const OverwriteJournalContext journalContext{
        .failWrites     = settings.failOverwriteJournalWrites,
        .deviceIdentity = OverwriteJournalDeviceIdentity(settings.connectionDevicePuid, settings.connectionHost, commandPath),
    };
    auto tempPuidMissing = std::make_shared<std::atomic_bool>(false);
    auto tempPuidPresent = std::make_shared<std::atomic_bool>(false);
    hr                   = RunBackendCommand(
        [commandPath,
         stagingFile,
         sizeBytes,
         transmitHash,
         payloadOwner,
         allowOverwrite,
         verifyLevel,
         decidedDestinationPersistentId = std::move(decidedDestinationPersistentId),
         createdObjectPuidUnsupported,
         journalContext,
         tempPuidMissing,
         tempPuidPresent](IMtpBackend& backend) noexcept
    {
        static_cast<void>(payloadOwner);
        if (! allowOverwrite)
        {
            return CommitWriterCreateDirect(backend, commandPath, stagingFile, sizeBytes);
        }

        // R0c-OR2: occupancy is decided live, never from a path cache that may predate another
        // writer on the device.
        backend.RefreshPathOccupancy(commandPath);
        unsigned long existingAttributes = 0;
        HRESULT commandHr                = backend.GetAttributes(commandPath, existingAttributes);
        if (commandHr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || commandHr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND))
        {
            commandHr = backend.WriteFileFromHandle(commandPath, stagingFile, sizeBytes, true);
            if (FAILED(commandHr))
            {
                return commandHr;
            }

            return VerifyCommittedOverwrite(backend, commandPath, verifyLevel, stagingFile, sizeBytes, transmitHash);
        }
        if (FAILED(commandHr))
        {
            return commandHr;
        }
        if ((existingAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0)
        {
            return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
        }
        if (createdObjectPuidUnsupported)
        {
            constexpr HRESULT unsupportedHr = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            Debug::Perf::EmitValue(L"mtp.overwrite.temp_puid_policy_blocked", 1u, unsupportedHr);
            return unsupportedHr;
        }

        return CommitWriterOverwriteWithTempSwap(backend,
                                                 commandPath,
                                                 decidedDestinationPersistentId,
                                                 stagingFile,
                                                 sizeBytes,
                                                 transmitHash,
                                                 verifyLevel,
                                                 journalContext,
                                                 tempPuidMissing,
                                                 tempPuidPresent);
    },
        journalContext.deviceIdentity,
        MtpBackendCommandKind::Mutating);
    if (tempPuidPresent->load(std::memory_order_acquire))
    {
        RecordCreatedObjectPuidProbe(true);
    }
    if (tempPuidMissing->load(std::memory_order_acquire))
    {
        RecordCreatedObjectPuidProbe(false);
    }
    return hr;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetFileBasicInformation(const wchar_t* path, FileSystemBasicInformation* info) noexcept
{
    if (! info)
    {
        return E_POINTER;
    }
    if (info->sizeBytes < sizeof(FileSystemBasicInformation))
    {
        return E_INVALIDARG;
    }
    FileSystemBasicInformationWithSize::SetSizeIfRequested(*info, UINT64_MAX);

    std::wstring normalized;
    HRESULT hr = NormalizeInputPath(path, normalized);
    if (FAILED(hr))
    {
        return hr;
    }
    hr = CheckConnected();
    if (FAILED(hr))
    {
        return hr;
    }

    auto infoResult                = std::make_shared<FileSystemBasicInformation>();
    *infoResult                    = *info;
    const std::wstring commandPath = normalized;
    hr = RunBackendCommand([commandPath, infoResult](IMtpBackend& backend) noexcept { return backend.GetBasicInformation(commandPath, *infoResult); },
                           OverwriteJournalIdentityForPath(commandPath));
    if (FAILED(hr))
    {
        return hr;
    }

    *info = *infoResult;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::SetFileBasicInformation(const wchar_t* path, const FileSystemBasicInformation* info) noexcept
{
    static_cast<void>(path);
    if (! info)
    {
        return E_POINTER;
    }
    if (info->sizeBytes != sizeof(FileSystemBasicInformation))
    {
        return E_INVALIDARG;
    }

    const HRESULT hr = CheckMutationAllowed();
    if (FAILED(hr))
    {
        return hr;
    }

    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetItemProperties(const wchar_t* path, const char** jsonUtf8) noexcept
{
    if (! jsonUtf8)
    {
        return E_POINTER;
    }
    *jsonUtf8 = nullptr;

    std::wstring normalized;
    HRESULT hr = NormalizeInputPath(path, normalized);
    if (FAILED(hr))
    {
        return hr;
    }
    hr = CheckConnected();
    if (FAILED(hr))
    {
        return hr;
    }

    auto jsonResult = std::make_shared<std::string>();
    {
        const std::wstring commandPath = normalized;
        hr = RunBackendCommand([commandPath, jsonResult](IMtpBackend& backend) noexcept { return backend.GetItemProperties(commandPath, *jsonResult); },
                               OverwriteJournalIdentityForPath(commandPath));
    }
    if (FAILED(hr))
    {
        return hr;
    }

    std::lock_guard lock(_jsonMutex);
    *jsonUtf8 = StoreJson(_itemPropertiesJson, std::move(*jsonResult));
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::CreateDirectory(const wchar_t* path) noexcept
{
    HRESULT hr = CheckMutationAllowed();
    if (FAILED(hr))
    {
        return hr;
    }

    std::wstring normalized;
    hr = NormalizeInputPath(path, normalized);
    if (FAILED(hr))
    {
        return hr;
    }

    const std::wstring commandPath = normalized;
    return RunBackendCommand([commandPath](IMtpBackend& backend) noexcept {
        return backend.CreateDirectory(commandPath);
    }, OverwriteJournalIdentityForPath(commandPath), MtpBackendCommandKind::Mutating);
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetDirectorySize(
    const wchar_t* path, FileSystemFlags flags, IFileSystemDirectorySizeCallback* callback, void* cookie, FileSystemDirectorySizeResult* result) noexcept
{
    if (! result)
    {
        return E_POINTER;
    }
    if (result->sizeBytes != sizeof(FileSystemDirectorySizeResult))
    {
        return E_INVALIDARG;
    }

    result->totalBytes     = 0;
    result->fileCount      = 0;
    result->directoryCount = 0;
    result->status         = S_OK;

    std::wstring normalized;
    HRESULT hr = NormalizeInputPath(path, normalized);
    if (FAILED(hr))
    {
        result->status = hr;
        return hr;
    }
    hr = CheckConnected();
    if (FAILED(hr))
    {
        result->status = hr;
        return hr;
    }

    uint64_t scannedEntries = 0;
    hr                      = AccumulateDirectorySize(normalized, (flags & FILESYSTEM_FLAG_RECURSIVE) != 0, callback, cookie, *result, scannedEntries);
    if (SUCCEEDED(hr) && callback)
    {
        hr = callback->DirectorySizeProgress(scannedEntries, result->totalBytes, result->fileCount, result->directoryCount, nullptr, cookie);
    }
    result->status = hr;
    return hr;
}

void FileSystemMtp::ReportSourceDiscovery(std::wstring_view normalizedSource, Common::FileOperations::DiscoveryScope& discovery) noexcept
{
    if (! discovery.IsActive())
    {
        return;
    }

    // Results leave the command through shared state, never through this frame: a command the
    // watchdog abandons keeps running on a detached worker after this function has returned.
    struct SourceSummary final
    {
        SourceSummary() noexcept                       = default;
        SourceSummary(const SourceSummary&)            = delete;
        SourceSummary& operator=(const SourceSummary&) = delete;
        SourceSummary(SourceSummary&&)                 = delete;
        SourceSummary& operator=(SourceSummary&&)      = delete;

        std::atomic_bool known{false};
        std::atomic_bool servedFromCache{false};
        std::atomic<unsigned long> attributes{0};
        std::atomic<uint64_t> sizeBytes{0};
    };
    auto summary = std::make_shared<SourceSummary>();
    const std::wstring commandPath(normalizedSource);
    const auto startedAt = std::chrono::steady_clock::now();
    const HRESULT hr     = RunBackendCommand(
        [commandPath, summary](IMtpBackend& backend) noexcept
    {
        unsigned long attributes = 0;
        uint64_t sizeBytes       = 0;
        bool servedFromCache     = false;
        const HRESULT lookupHr   = backend.GetCachedItemSummary(commandPath, attributes, sizeBytes, servedFromCache);
        if (SUCCEEDED(lookupHr))
        {
            summary->attributes.store(attributes, std::memory_order_release);
            summary->sizeBytes.store(sizeBytes, std::memory_order_release);
            summary->servedFromCache.store(servedFromCache, std::memory_order_release);
            summary->known.store(true, std::memory_order_release);
        }
        return lookupHr;
    },
        OverwriteJournalIdentityForPath(commandPath));
    const bool known = SUCCEEDED(hr) && summary->known.load(std::memory_order_acquire);
    // The measured cost of describing the source: one command dispatch, and whether the backend
    // answered from its path cache or had to ask the device.
    Debug::Perf::Emit(L"FileOps.Mtp.Discovery.SourceLookupUs",
                      known && summary->servedFromCache.load(std::memory_order_acquire) ? L"served=cache" : (known ? L"served=device" : L"served=none"),
                      Debug::Perf::ElapsedUs(startedAt),
                      known ? 1u : 0u,
                      known && summary->servedFromCache.load(std::memory_order_acquire) ? 1u : 0u,
                      hr);

    if (! known)
    {
        // The mutation will say why; the item is still this call's work, of a size nobody knows.
        static_cast<void>(discovery.AddFileWithUnknownSize());
        return;
    }
    if ((summary->attributes.load(std::memory_order_acquire) & FILE_ATTRIBUTE_DIRECTORY) != 0)
    {
        // The device copies or moves a directory as one object; nothing beneath it is visited here.
        static_cast<void>(discovery.AddDirectory());
        return;
    }
    static_cast<void>(discovery.AddFile(summary->sizeBytes.load(std::memory_order_acquire)));
}

HRESULT FileSystemMtp::CopyOrMoveSingleItem(bool move,
                                            const wchar_t* sourcePath,
                                            const wchar_t* destinationPath,
                                            FileSystemFlags flags,
                                            const FileSystemOptions* options,
                                            IFileSystemCallback* callback,
                                            void* cookie,
                                            Common::FileOperations::DiscoveryScope& discovery,
                                            bool closeDiscoveryWhenFinal) noexcept
{
    const FileSystemOperation operationType = move ? FILESYSTEM_MOVE : FILESYSTEM_COPY;
    HRESULT hr                              = FileSystemOptionsHaveValidHeader(options) ? CheckMutationAllowed() : E_INVALIDARG;
    Settings settings;
    {
        std::lock_guard lock(_stateMutex);
        settings = _settings;
    }

    if (SUCCEEDED(hr))
    {
        std::wstring source;
        std::wstring dest;
        const bool allowOverwrite = (flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) != 0;
        hr                        = NormalizeInputPath(sourcePath, source);
        if (SUCCEEDED(hr))
        {
            hr = NormalizeInputPath(destinationPath, dest);
        }
        if (SUCCEEDED(hr))
        {
            hr = ReportSingleItemStartAndCheckCancel(operationType, sourcePath, destinationPath, options, callback, cookie);
        }
        if (SUCCEEDED(hr))
        {
            // The source is the whole of this item's work, known before the device mutates.
            ReportSourceDiscovery(source, discovery);
            if (closeDiscoveryWhenFinal)
            {
                discovery.Close();
            }

            const std::wstring commandSource        = source;
            const std::wstring commandDest          = dest;
            const std::string verifyLevel           = settings.byteVerifyOnOverwrite;
            const bool createdObjectPuidUnsupported = CreatedObjectPuidUnsupported();
            const OverwriteJournalContext journalContext{
                .failWrites     = settings.failOverwriteJournalWrites,
                .deviceIdentity = OverwriteJournalDeviceIdentity(settings.connectionDevicePuid, settings.connectionHost, commandDest),
            };
            const DeviceSourceOperation operation = move ? DeviceSourceOperation::Move : DeviceSourceOperation::Copy;
            auto tempPuidMissing                  = std::make_shared<std::atomic_bool>(false);
            auto tempPuidPresent                  = std::make_shared<std::atomic_bool>(false);
            hr                                    = RunBackendCommand(
                [commandSource,
                 commandDest,
                 operation,
                 allowOverwrite,
                 verifyLevel,
                 createdObjectPuidUnsupported,
                 journalContext,
                 tempPuidMissing,
                 tempPuidPresent](IMtpBackend& backend) mutable noexcept
            {
                return ExecuteDeviceSourceOperation(backend,
                                                    operation,
                                                    commandSource,
                                                    commandDest,
                                                    allowOverwrite,
                                                    verifyLevel,
                                                    createdObjectPuidUnsupported,
                                                    journalContext,
                                                    tempPuidMissing,
                                                    tempPuidPresent);
            },
                journalContext.deviceIdentity,
                MtpBackendCommandKind::Mutating);
            if (tempPuidPresent->load(std::memory_order_acquire))
            {
                RecordCreatedObjectPuidProbe(true);
            }
            if (tempPuidMissing->load(std::memory_order_acquire))
            {
                RecordCreatedObjectPuidProbe(false);
            }
        }
    }

    static_cast<void>(CompleteSingleItem(operationType, 0, sourcePath, destinationPath, hr, options, callback, cookie));
    return hr;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::CopyItem(const wchar_t* sourcePath,
                                                  const wchar_t* destinationPath,
                                                  FileSystemFlags flags,
                                                  const FileSystemOptions* options,
                                                  IFileSystemCallback* callback,
                                                  void* cookie) noexcept
{
    // One governed call is one discovery scope. The header is validated before the scope reads
    // it; the core still answers an invalid header with the E_INVALIDARG it always did.
    Common::FileOperations::DiscoveryScope discovery(FileSystemOptionsHaveValidHeader(options) ? options : nullptr);
    return CopyOrMoveSingleItem(false, sourcePath, destinationPath, flags, options, callback, cookie, discovery, true);
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::MoveItem(const wchar_t* sourcePath,
                                                  const wchar_t* destinationPath,
                                                  FileSystemFlags flags,
                                                  const FileSystemOptions* options,
                                                  IFileSystemCallback* callback,
                                                  void* cookie) noexcept
{
    Common::FileOperations::DiscoveryScope discovery(FileSystemOptionsHaveValidHeader(options) ? options : nullptr);
    return CopyOrMoveSingleItem(true, sourcePath, destinationPath, flags, options, callback, cookie, discovery, true);
}

HRESULT FileSystemMtp::DeleteSingleItem(const wchar_t* path,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie,
                                        Common::FileOperations::DiscoveryScope& discovery,
                                        bool closeDiscoveryWhenFinal) noexcept
{
    HRESULT hr = FileSystemOptionsHaveValidHeader(options) ? CheckMutationAllowed() : E_INVALIDARG;
    if (SUCCEEDED(hr))
    {
        std::wstring normalized;
        hr = NormalizeInputPath(path, normalized);
        if (SUCCEEDED(hr))
        {
            hr = ReportSingleItemStartAndCheckCancel(FILESYSTEM_DELETE, path, nullptr, options, callback, cookie);
        }
        if (SUCCEEDED(hr))
        {
            if ((flags & FILESYSTEM_FLAG_USE_RECYCLE_BIN) != 0)
            {
                hr = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
            }
            else
            {
                // The device removes a directory as one object, so the item is the whole total.
                ReportSourceDiscovery(normalized, discovery);
                if (closeDiscoveryWhenFinal)
                {
                    discovery.Close();
                }
                const std::wstring commandPath = normalized;
                const bool recursive           = (flags & FILESYSTEM_FLAG_RECURSIVE) != 0;
                hr                             = RunBackendCommand([commandPath, recursive](IMtpBackend& backend) noexcept {
                    return backend.DeleteItem(commandPath, recursive);
                }, OverwriteJournalIdentityForPath(commandPath), MtpBackendCommandKind::Mutating);
            }
        }
    }

    static_cast<void>(CompleteSingleItem(FILESYSTEM_DELETE, 0, path, nullptr, hr, options, callback, cookie));
    return hr;
}

HRESULT STDMETHODCALLTYPE
FileSystemMtp::DeleteItem(const wchar_t* path, FileSystemFlags flags, const FileSystemOptions* options, IFileSystemCallback* callback, void* cookie) noexcept
{
    Common::FileOperations::DiscoveryScope discovery(FileSystemOptionsHaveValidHeader(options) ? options : nullptr);
    return DeleteSingleItem(path, flags, options, callback, cookie, discovery, true);
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::RenameItem(const wchar_t* sourcePath,
                                                    const wchar_t* destinationPath,
                                                    FileSystemFlags flags,
                                                    const FileSystemOptions* options,
                                                    IFileSystemCallback* callback,
                                                    void* cookie) noexcept
{
    HRESULT hr = FileSystemOptionsHaveValidHeader(options) ? CheckMutationAllowed() : E_INVALIDARG;
    Settings settings;
    {
        std::lock_guard lock(_stateMutex);
        settings = _settings;
    }

    if (SUCCEEDED(hr))
    {
        std::wstring source;
        std::wstring dest;
        const bool allowOverwrite = (flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) != 0;
        hr                        = NormalizeInputPath(sourcePath, source);
        if (SUCCEEDED(hr))
        {
            hr = NormalizeInputPath(destinationPath, dest);
        }
        if (SUCCEEDED(hr))
        {
            hr = ReportSingleItemStartAndCheckCancel(FILESYSTEM_RENAME, sourcePath, destinationPath, options, callback, cookie);
        }
        if (SUCCEEDED(hr))
        {
            const std::wstring commandSource        = source;
            const std::wstring commandDest          = dest;
            const std::string verifyLevel           = settings.byteVerifyOnOverwrite;
            const bool createdObjectPuidUnsupported = CreatedObjectPuidUnsupported();
            const OverwriteJournalContext journalContext{
                .failWrites     = settings.failOverwriteJournalWrites,
                .deviceIdentity = OverwriteJournalDeviceIdentity(settings.connectionDevicePuid, settings.connectionHost, commandDest),
            };
            auto tempPuidMissing = std::make_shared<std::atomic_bool>(false);
            auto tempPuidPresent = std::make_shared<std::atomic_bool>(false);
            hr                   = RunBackendCommand(
                [commandSource, commandDest, allowOverwrite, verifyLevel, createdObjectPuidUnsupported, journalContext, tempPuidMissing, tempPuidPresent](
                    IMtpBackend& backend) mutable noexcept
            {
                return ExecuteDeviceSourceOperation(backend,
                                                    DeviceSourceOperation::Rename,
                                                    commandSource,
                                                    commandDest,
                                                    allowOverwrite,
                                                    verifyLevel,
                                                    createdObjectPuidUnsupported,
                                                    journalContext,
                                                    tempPuidMissing,
                                                    tempPuidPresent);
            },
                journalContext.deviceIdentity,
                MtpBackendCommandKind::Mutating);
            if (tempPuidPresent->load(std::memory_order_acquire))
            {
                RecordCreatedObjectPuidProbe(true);
            }
            if (tempPuidMissing->load(std::memory_order_acquire))
            {
                RecordCreatedObjectPuidProbe(false);
            }
        }
    }

    static_cast<void>(CompleteSingleItem(FILESYSTEM_RENAME, 0, sourcePath, destinationPath, hr, options, callback, cookie));
    return hr;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::CopyItems(const wchar_t* const* sourcePaths,
                                                   unsigned long count,
                                                   const wchar_t* destinationFolder,
                                                   FileSystemFlags flags,
                                                   const FileSystemOptions* options,
                                                   IFileSystemCallback* callback,
                                                   void* cookie) noexcept
{
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }
    return CopyOrMoveItems(false, sourcePaths, count, destinationFolder, flags, options, callback, cookie);
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::MoveItems(const wchar_t* const* sourcePaths,
                                                   unsigned long count,
                                                   const wchar_t* destinationFolder,
                                                   FileSystemFlags flags,
                                                   const FileSystemOptions* options,
                                                   IFileSystemCallback* callback,
                                                   void* cookie) noexcept
{
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }
    return CopyOrMoveItems(true, sourcePaths, count, destinationFolder, flags, options, callback, cookie);
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::DeleteItems(const wchar_t* const* paths,
                                                     unsigned long count,
                                                     FileSystemFlags flags,
                                                     const FileSystemOptions* options,
                                                     IFileSystemCallback* callback,
                                                     void* cookie) noexcept
{
    if (! paths && count > 0)
    {
        return E_POINTER;
    }
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }

    // One governed call is one discovery scope for every selected root; it closes once, after
    // the last root, when this frame ends.
    Common::FileOperations::DiscoveryScope discovery(options);
    HRESULT finalHr = S_OK;
    for (unsigned long index = 0; index < count; ++index)
    {
        SingleItemIndexCallback indexedCallback(callback, index);
        IFileSystemCallback* itemCallback = callback ? &indexedCallback : nullptr;
        const HRESULT hr                  = DeleteSingleItem(paths[index], flags, options, itemCallback, cookie, discovery, false);
        if (FAILED(hr) && SUCCEEDED(finalHr))
        {
            finalHr = hr;
        }
    }
    return finalHr;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::RenameItems(const FileSystemRenamePair* items,
                                                     unsigned long count,
                                                     FileSystemFlags flags,
                                                     const FileSystemOptions* options,
                                                     IFileSystemCallback* callback,
                                                     void* cookie) noexcept
{
    if (! items && count > 0)
    {
        return E_POINTER;
    }
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }

    HRESULT finalHr = S_OK;
    for (unsigned long index = 0; index < count; ++index)
    {
        if (items[index].sizeBytes != sizeof(FileSystemRenamePair))
        {
            finalHr = E_INVALIDARG;
            static_cast<void>(CompleteSingleItem(FILESYSTEM_RENAME, index, items[index].sourcePath, items[index].newName, finalHr, options, callback, cookie));
            continue;
        }

        std::wstring source;
        HRESULT hr = NormalizeInputPath(items[index].sourcePath, source);
        std::wstring dest;
        if (SUCCEEDED(hr))
        {
            dest = FileSystemMtpInternal::JoinPath(ParentPath(source), items[index].newName ? std::wstring_view(items[index].newName) : std::wstring_view());
            SingleItemIndexCallback indexedCallback(callback, index);
            IFileSystemCallback* itemCallback = callback ? &indexedCallback : nullptr;
            hr                                = RenameItem(source.c_str(), dest.c_str(), flags, options, itemCallback, cookie);
        }
        if (FAILED(hr) && SUCCEEDED(finalHr))
        {
            finalHr = hr;
        }
    }
    return finalHr;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetMenuItems(const NavigationMenuItem** items, unsigned int* count) noexcept
{
    if (! items || ! count)
    {
        return E_POINTER;
    }

    *items = nullptr;
    *count = 0;

    std::vector<MtpItem> rootItems;
    auto rootItemsResult = std::make_shared<std::vector<MtpItem>>();
    HRESULT hr           = RunBackendCommand([rootItemsResult](IMtpBackend& backend) noexcept { return backend.EnumerateDirectory(L"/", *rootItemsResult); },
                                             OverwriteJournalIdentityForPath(L"/"));
    if (SUCCEEDED(hr))
    {
        rootItems = std::move(*rootItemsResult);
    }

    std::lock_guard lock(_stateMutex);
    _menuEntries.clear();
    _menuEntryView.clear();

    if (FAILED(hr) || rootItems.empty())
    {
        _menuEntries.push_back(MenuEntry{
            .label = LoadStringResource(g_hInstance, IDS_FILESYSTEMMTP_MENU_NO_DEVICES),
            .flags = NAV_MENU_ITEM_FLAG_DISABLED,
        });
    }
    else
    {
        unsigned int commandId = 1;
        for (const MtpItem& item : rootItems)
        {
            _menuEntries.push_back(MenuEntry{
                .label     = item.name,
                .path      = FileSystemMtpInternal::JoinPath(L"/", item.name),
                .iconPath  = FileSystemMtpInternal::JoinPath(L"/", item.name),
                .flags     = NAV_MENU_ITEM_FLAG_NONE,
                .commandId = commandId,
            });
            ++commandId;
        }
    }

    _menuEntryView.reserve(_menuEntries.size());
    for (const MenuEntry& entry : _menuEntries)
    {
        _menuEntryView.push_back(NavigationMenuItem{
            .flags     = entry.flags,
            .label     = entry.label.empty() ? nullptr : entry.label.c_str(),
            .path      = entry.path.empty() ? nullptr : entry.path.c_str(),
            .iconPath  = entry.iconPath.empty() ? nullptr : entry.iconPath.c_str(),
            .commandId = entry.commandId,
        });
    }

    *items = _menuEntryView.empty() ? nullptr : _menuEntryView.data();
    *count = static_cast<unsigned int>(_menuEntryView.size());
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::ExecuteMenuCommand(unsigned int commandId) noexcept
{
    INavigationMenuCallback* callback = nullptr;
    void* cookie                      = nullptr;
    std::wstring path;

    {
        std::lock_guard lock(_stateMutex);
        for (const MenuEntry& entry : _menuEntries)
        {
            if (entry.commandId == commandId && ! entry.path.empty())
            {
                callback = _navigationMenuCallback;
                cookie   = _navigationMenuCookie;
                path     = entry.path;
                if (callback)
                {
                    ++_navigationMenuActiveCallbacks;
                }
                break;
            }
        }
    }

    if (! callback || path.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    auto callbackComplete = wil::scope_exit([&]() noexcept
    {
        std::lock_guard lock(_stateMutex);
        if (_navigationMenuActiveCallbacks > 0u)
        {
            --_navigationMenuActiveCallbacks;
        }
        _navigationMenuCallbackCv.notify_all();
    });

    return callback->NavigationMenuRequestNavigate(path.c_str(), cookie);
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::SetCallback(INavigationMenuCallback* callback, void* cookie) noexcept
{
    std::unique_lock lock(_stateMutex);
    _navigationMenuCallback = callback;
    _navigationMenuCookie   = callback ? cookie : nullptr;
    if (! callback)
    {
        _navigationMenuCallbackCv.wait(lock, [&]() noexcept { return _navigationMenuActiveCallbacks == 0u; });
    }
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetDriveInfo(const wchar_t* path, DriveInfo* info) noexcept
{
    if (! info)
    {
        return E_POINTER;
    }

    std::wstring normalized;
    HRESULT hr = NormalizeInputPath(path ? path : L"/", normalized);
    if (FAILED(hr))
    {
        return hr;
    }

    std::lock_guard lock(_stateMutex);
    const auto segments = SplitPathSegments(normalized);
    _driveDisplayName   = segments.empty() ? std::wstring(L"MTP") : std::wstring(segments.front());
    _driveVolumeLabel   = _driveDisplayName;

    _driveInfo = {
        .flags       = static_cast<DriveInfoFlags>(DRIVE_INFO_FLAG_HAS_DISPLAY_NAME | DRIVE_INFO_FLAG_HAS_VOLUME_LABEL | DRIVE_INFO_FLAG_HAS_FILE_SYSTEM),
        .displayName = _driveDisplayName.c_str(),
        .volumeLabel = _driveVolumeLabel.c_str(),
        .fileSystem  = _driveFileSystem.c_str(),
        .totalBytes  = 0,
        .freeBytes   = 0,
        .usedBytes   = 0,
    };

    *info = _driveInfo;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::GetDriveMenuItems(const wchar_t* path, const NavigationMenuItem** items, unsigned int* count) noexcept
{
    static_cast<void>(path);
    if (! items || ! count)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_stateMutex);
    _driveMenuEntries.clear();
    _driveMenuEntryView.clear();
    _driveMenuEntries.push_back(MenuEntry{
        .label     = LoadStringResource(g_hInstance, IDS_FILESYSTEMMTP_MENU_PROPERTIES),
        .flags     = NAV_MENU_ITEM_FLAG_DISABLED,
        .commandId = DRIVE_INFO_COMMAND_PROPERTIES,
    });
    _driveMenuEntries.push_back(MenuEntry{
        .label     = LoadStringResource(g_hInstance, IDS_FILESYSTEMMTP_MENU_DISCONNECT),
        .flags     = NAV_MENU_ITEM_FLAG_NONE,
        .commandId = DRIVE_INFO_COMMAND_CLEANUP,
    });

    for (const MenuEntry& entry : _driveMenuEntries)
    {
        _driveMenuEntryView.push_back(NavigationMenuItem{
            .flags     = entry.flags,
            .label     = entry.label.c_str(),
            .path      = nullptr,
            .iconPath  = nullptr,
            .commandId = entry.commandId,
        });
    }

    *items = _driveMenuEntryView.data();
    *count = static_cast<unsigned int>(_driveMenuEntryView.size());
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMtp::ExecuteDriveMenuCommand(unsigned int commandId, const wchar_t* path) noexcept
{
    static_cast<void>(path);
    if (commandId == DRIVE_INFO_COMMAND_CLEANUP)
    {
        std::shared_ptr<IMtpBackend> backend;
        MtpDetachedBackendWorker detachedWorker;
        {
            std::lock_guard lock(_stateMutex);
            _disconnected = true;
            backend       = _backend;
            if (_backendWorker)
            {
                detachedWorker = _backendWorker->DetachForQuarantine(HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED));
                _backendWorker.reset();
            }
            AbandonBackendSessionLocked(backend);
        }

        QueueBackendCancel(backend);
        if (detachedWorker.worker.joinable())
        {
            std::lock_guard lock(MtpQuarantineMutex());
            MtpQuarantineCommands().emplace_back(std::move(detachedWorker.worker), std::move(detachedWorker.exitStatus));
        }
        return S_OK;
    }

    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

const char* FileSystemMtp::StoreJson(JsonReturnBuffers& buffers, std::string jsonUtf8) noexcept
{
    buffers.active    = static_cast<uint8_t>((buffers.active + 1u) % buffers.slots.size());
    std::string& slot = buffers.slots[buffers.active];
    slot.clear();
    slot.append(jsonUtf8);
    return slot.c_str();
}

std::string FileSystemMtp::BuildConfigurationJson() const
{
    Settings settings;
    {
        std::lock_guard lock(_stateMutex);
        settings = _settings;
    }

    return std::format(R"json({{"version":1,"readOnly":{},"byteVerifyOnOverwrite":"{}","commandTimeoutMs":{},"enumerationPageSize":{}}})json",
                       BoolText(settings.readOnly),
                       settings.byteVerifyOnOverwrite,
                       settings.commandTimeoutMs,
                       settings.enumerationPageSize);
}

std::string FileSystemMtp::BuildCapabilitiesJson(std::wstring_view path) const
{
    Settings settings;
    std::wstring configuredRoot;
    bool backendSupportsWrite = false;
    bool backendLiveWpd       = false;
    bool disconnected         = false;
    {
        std::lock_guard lock(_stateMutex);
        settings       = _settings;
        configuredRoot = _rootPath;
        if (_backend)
        {
            const FileSystemMtpInternal::MtpBackendInfo backendInfo = _backend->GetInfo();
            backendSupportsWrite                                    = backendInfo.supportsWrite;
            backendLiveWpd                                          = backendInfo.liveWpd;
        }
        disconnected = _disconnected;
    }

    const bool read  = ! disconnected;
    const bool write = read && ! settings.readOnly && backendSupportsWrite;
    const std::wstring_view deviceIdentity =
        ! settings.connectionDevicePuid.empty()
            ? std::wstring_view(settings.connectionDevicePuid)
            : (! settings.connectionHost.empty() ? std::wstring_view(settings.connectionHost) : std::wstring_view(L"unconfigured-device"));
    const std::wstring_view storageIdentity = configuredRoot.empty() ? path : std::wstring_view(configuredRoot);
    const std::string rootId = std::format("mtp-storage:{}:{}", JsonEscapeUtf8(Utf8FromUtf16(deviceIdentity)), JsonEscapeUtf8(Utf8FromUtf16(storageIdentity)));
    return std::format(
        R"json(
{{
  "version": 2,
  "pathProfile": "mtp-device-storage",
  "rootId": "{}",
  "operations": {{
    "copy": {},
    "move": {},
    "nativeMove": false,
    "delete": false,
    "rename": false,
    "createDirectory": {},
    "properties": {},
    "read": {},
    "write": {},
    "recycle": false,
    "randomWrite": false,
    "watch": false,
    "search": false,
    "byteVerifyOnOverwrite": "{}"
  }},
  "concurrency": {{
    "copyMoveMax": 1,
    "deleteMax": 1,
    "deleteRecycleBinMax": 0
  }},
  "transfer": {{
    "export": {{ "copy": ["*"], "move": [] }},
    "import": {{ "copy": {}, "move": [] }}
  }},
  "identity": {{ "object": "providerPersistentId", "revision": "none", "boundDelete": false, "conditionalDelete": false }},
  "publication": {{ "exclusiveStage": false, "conditionalPublish": false, "committedSize": true }},
  "links": {{ "preserveFileLink": false, "preserveDirectoryLink": false, "retargetInTree": false, "exactLinkRemoval": false }},
  "metadata": {{ "motw": "reported-loss", "alternateStreams": "reported-loss", "extendedAttributes": "reported-loss", "sparse": "reported-loss", "efs": "reported-loss" }},
  "verification": {{ "hostReadback": false, "providerProof": "none" }},
  "cancellation": {{ "abort": false, "deadline": false, "routeClass": "providerWatchdog", "providerWatchdogTimeoutMs": {} }},
  "names": {{
    "pathTextStableIdentity": true,
    "comparison": "ordinalCaseSensitive",
    "normalization": "none",
    "preferredSeparator": "/",
    "acceptedSeparators": ["/"],
    "casePreserving": true,
    "caseOnlyRename": "supported",
    "maxComponentUtf16": 255
  }},
  "directories": {{ "model": "providerVirtual" }},
  "mtp": {{
    "backend": "{}",
    "verifyDeviceStorageOnlyWith": "deviceReread"
  }}
}}
)json",
        rootId,
        BoolText(write),
        BoolText(write),
        BoolText(write),
        BoolText(read),
        BoolText(read),
        BoolText(write),
        settings.byteVerifyOnOverwrite,
        write ? R"(["*"])" : "[]",
        settings.commandTimeoutMs,
        backendLiveWpd ? "wpd" : "fake");
}

HRESULT FileSystemMtp::NormalizeInputPath(const wchar_t* path, std::wstring& normalized) const noexcept
{
    if (! path)
    {
        return E_POINTER;
    }

    const std::wstring input = NormalizeMtpPath(path);

    std::wstring rootPath;
    {
        std::lock_guard lock(_stateMutex);
        rootPath = _rootPath;
    }

    if (rootPath.empty() || rootPath == L"/")
    {
        normalized = input;
        return S_OK;
    }

    if (IsConnectionRootPath(input))
    {
        normalized = JoinRootAndChildPath(rootPath, ConnectionPathSuffix(input));
        return S_OK;
    }

    if (input == rootPath || input.rfind(rootPath + L"/", 0) == 0)
    {
        normalized = input;
        return S_OK;
    }

    normalized = JoinRootAndChildPath(rootPath, input);
    return S_OK;
}

bool FileSystemMtp::MutationsAllowed() const noexcept
{
    std::lock_guard lock(_stateMutex);
    return ! _disconnected && _backend && _backend->GetInfo().supportsWrite && ! _settings.readOnly;
}

HRESULT FileSystemMtp::CheckMutationAllowed() const noexcept
{
    std::lock_guard lock(_stateMutex);
    if (_disconnected)
    {
        return HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED);
    }
    if (_backend && _backend->GetInfo().supportsWrite && ! _settings.readOnly)
    {
        return S_OK;
    }

    return HRESULT_FROM_WIN32(ERROR_WRITE_PROTECT);
}

HRESULT FileSystemMtp::CheckConnected() const noexcept
{
    std::lock_guard lock(_stateMutex);
    return _disconnected ? HRESULT_FROM_WIN32(ERROR_DEVICE_NOT_CONNECTED) : S_OK;
}

bool FileSystemMtp::CreatedObjectPuidUnsupported() const noexcept
{
    std::lock_guard lock(_stateMutex);
    return _createdObjectPuidPolicy == CreatedObjectPuidPolicy::Unsupported;
}

void FileSystemMtp::RecordCreatedObjectPuidProbe(bool supported) noexcept
{
    std::lock_guard lock(_stateMutex);
    _createdObjectPuidPolicy = supported ? CreatedObjectPuidPolicy::Supported : CreatedObjectPuidPolicy::Unsupported;
}

HRESULT FileSystemMtp::CompleteSingleItem(FileSystemOperation operationType,
                                          unsigned long itemIndex,
                                          const wchar_t* sourcePath,
                                          const wchar_t* destinationPath,
                                          HRESULT status,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept
{
    if (! callback)
    {
        return S_OK;
    }

    FileSystemOptions mutableOptions{};
    FileSystemOptions* mutableOptionsPtr = nullptr;
    if (options)
    {
        mutableOptions    = *options;
        mutableOptionsPtr = &mutableOptions;
    }

    return callback->FileSystemItemCompleted(operationType, itemIndex, sourcePath, destinationPath, status, nullptr, mutableOptionsPtr, cookie);
}

HRESULT FileSystemMtp::ReportSingleItemStartAndCheckCancel(FileSystemOperation operationType,
                                                           const wchar_t* sourcePath,
                                                           const wchar_t* destinationPath,
                                                           const FileSystemOptions* options,
                                                           IFileSystemCallback* callback,
                                                           void* cookie) noexcept
{
    const HRESULT operationControlHr = FileSystemCheckOperationControl(options);
    if (FAILED(operationControlHr))
    {
        return operationControlHr;
    }

    if (! callback)
    {
        return S_OK;
    }

    FileSystemOptions mutableOptions{};
    FileSystemOptions* mutableOptionsPtr = nullptr;
    if (options)
    {
        mutableOptions    = *options;
        mutableOptionsPtr = &mutableOptions;
    }

    const HRESULT progressHr = callback->FileSystemProgress(operationType, 1, 0, 0, 0, sourcePath, destinationPath, 0, 0, mutableOptionsPtr, 0, cookie);
    if (FAILED(progressHr))
    {
        return progressHr;
    }

    BOOL cancel            = FALSE;
    const HRESULT cancelHr = callback->FileSystemShouldCancel(&cancel, cookie);
    if (FAILED(cancelHr))
    {
        return cancelHr;
    }

    return cancel != FALSE ? HRESULT_FROM_WIN32(ERROR_CANCELLED) : S_OK;
}

HRESULT FileSystemMtp::CopyOrMoveItems(bool move,
                                       const wchar_t* const* sourcePaths,
                                       unsigned long count,
                                       const wchar_t* destinationFolder,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept
{
    if (! sourcePaths && count > 0)
    {
        return E_POINTER;
    }
    if (! destinationFolder)
    {
        return E_POINTER;
    }

    std::wstring destFolder;
    HRESULT finalHr = NormalizeInputPath(destinationFolder, destFolder);
    if (FAILED(finalHr))
    {
        return finalHr;
    }

    // One governed call is one discovery scope for every selected root; it closes once, after
    // the last root, when this frame ends. The callers validated the options header.
    Common::FileOperations::DiscoveryScope discovery(options);
    for (unsigned long index = 0; index < count; ++index)
    {
        std::wstring source;
        HRESULT hr = NormalizeInputPath(sourcePaths[index], source);
        std::wstring dest;
        if (SUCCEEDED(hr))
        {
            dest = FileSystemMtpInternal::JoinPath(destFolder, LeafName(source));
            SingleItemIndexCallback indexedCallback(callback, index);
            IFileSystemCallback* itemCallback = callback ? &indexedCallback : nullptr;
            hr = CopyOrMoveSingleItem(move, source.c_str(), dest.c_str(), flags, options, itemCallback, cookie, discovery, false);
        }

        if (FAILED(hr) && SUCCEEDED(finalHr))
        {
            finalHr = hr;
        }
    }

    return finalHr;
}

HRESULT FileSystemMtp::AccumulateDirectorySize(std::wstring_view path,
                                               bool recursive,
                                               IFileSystemDirectorySizeCallback* callback,
                                               void* cookie,
                                               FileSystemDirectorySizeResult& result,
                                               uint64_t& scannedEntries) noexcept
{
    HRESULT hr = CheckConnected();
    if (FAILED(hr))
    {
        return hr;
    }

    unsigned long attrs = 0;
    {
        auto attrsResult = std::make_shared<unsigned long>(0);
        const std::wstring commandPath(path);
        hr = RunBackendCommand([commandPath, attrsResult](IMtpBackend& backend) noexcept { return backend.GetAttributes(commandPath, *attrsResult); },
                               OverwriteJournalIdentityForPath(commandPath));
        if (SUCCEEDED(hr))
        {
            attrs = *attrsResult;
        }
    }
    if (FAILED(hr))
    {
        return hr;
    }

    if (callback)
    {
        const std::wstring currentPath(path);
        hr = callback->DirectorySizeProgress(scannedEntries, result.totalBytes, result.fileCount, result.directoryCount, currentPath.c_str(), cookie);
        if (FAILED(hr))
        {
            return hr;
        }

        BOOL cancel            = FALSE;
        const HRESULT cancelHr = callback->DirectorySizeShouldCancel(&cancel, cookie);
        if (FAILED(cancelHr))
        {
            return cancelHr;
        }
        if (cancel)
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }
    }

    if ((attrs & FILE_ATTRIBUTE_DIRECTORY) == 0)
    {
        hr = CheckConnected();
        if (FAILED(hr))
        {
            return hr;
        }

        uint64_t fileSizeBytes = 0;
        {
            auto sizeResult = std::make_shared<uint64_t>(0);
            const std::wstring commandPath(path);
            hr = RunBackendCommand([commandPath, sizeResult](IMtpBackend& backend) noexcept { return backend.GetFileSize(commandPath, *sizeResult); },
                                   OverwriteJournalIdentityForPath(commandPath));
            if (SUCCEEDED(hr))
            {
                fileSizeBytes = *sizeResult;
            }
        }
        if (FAILED(hr))
        {
            return hr;
        }

        result.totalBytes += fileSizeBytes;
        ++result.fileCount;
        ++scannedEntries;
        return callback ? callback->DirectorySizeProgress(
                              scannedEntries, result.totalBytes, result.fileCount, result.directoryCount, std::wstring(path).c_str(), cookie)
                        : S_OK;
    }

    hr = CheckConnected();
    if (FAILED(hr))
    {
        return hr;
    }

    std::vector<MtpItem> children;
    {
        auto childrenResult = std::make_shared<std::vector<MtpItem>>();
        const std::wstring commandPath(path);
        hr = RunBackendCommand([commandPath, childrenResult](IMtpBackend& backend) noexcept {
            return backend.EnumerateDirectory(commandPath, *childrenResult);
        }, OverwriteJournalIdentityForPath(commandPath));
        if (SUCCEEDED(hr))
        {
            children = std::move(*childrenResult);
        }
    }
    if (FAILED(hr))
    {
        return hr;
    }

    for (const MtpItem& child : children)
    {
        const std::wstring childPath = FileSystemMtpInternal::JoinPath(path, child.name);
        ++scannedEntries;
        if ((child.attributes & FILE_ATTRIBUTE_DIRECTORY) != 0)
        {
            ++result.directoryCount;
            if (recursive)
            {
                hr = AccumulateDirectorySize(childPath, recursive, callback, cookie, result, scannedEntries);
                if (FAILED(hr))
                {
                    return hr;
                }
            }
        }
        else
        {
            result.totalBytes += child.sizeBytes;
            ++result.fileCount;
        }

        if (callback)
        {
            hr = callback->DirectorySizeProgress(scannedEntries, result.totalBytes, result.fileCount, result.directoryCount, childPath.c_str(), cookie);
            if (FAILED(hr))
            {
                return hr;
            }
        }
    }

    return S_OK;
}

[[nodiscard]] const char* GetFileSystemMtpStaticConfigurationSchema() noexcept
{
    return FileSystemMtp::StaticConfigurationSchema();
}

void ShutdownFileSystemMtpModule() noexcept
{
    SweepMtpQuarantinedCommands();
}

bool CanUnloadFileSystemMtpModule() noexcept
{
    SweepMtpQuarantinedCommands();

    if (MtpPendingCancelRequests().load(std::memory_order_acquire) != 0u)
    {
        return false;
    }

    std::lock_guard lock(MtpQuarantineMutex());
    return MtpQuarantineCommands().empty();
}

bool RetainFileSystemMtpModuleUntilProcessExit() noexcept
{
    return ! CanUnloadFileSystemMtpModule();
}
