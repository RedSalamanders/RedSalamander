#include <algorithm>
#include <array>
#include <atomic>
#include <charconv>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <cwctype>
#include <filesystem>
#include <format>
#include <limits>
#include <memory>
#include <mutex>
#include <new>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <strsafe.h>
#include <system_error>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#include <KnownFolders.h>
#include <pathcch.h>
#include <shlobj_core.h>
#pragma comment(lib, "pathcch.lib")

#pragma warning(push)
// WIL: C4625 (copy ctor deleted), C4626 (copy assign deleted), C5026 (move ctor deleted), C5027 (move assign deleted)
#pragma warning(disable : 4625 4626 5026 5027 28182)
#include <wil/filesystem.h>
#include <wil/resource.h>
#include <wil/win32_helpers.h>
#pragma warning(pop)

#pragma warning(push)
// (C6297) Arithmetic overflow. Results might not be an expected value.
// (C28182) Dereferencing NULL pointer.'cur_key->next' contains the same NULL value as 'removed_item' did..
#pragma warning(disable : 6297 28182)
#include <yyjson.h>
#pragma warning(pop)

#include "SettingsStore.h"

#include "Common.Tests.SandboxPath.h"
#include "Helpers.h"
#include "LocalFileTransaction.h"
#include "PathUtils.h"
#include "ThemeDefinitionIo.h"
#include "Version.h"

namespace
{
constexpr wchar_t kCompanyDirectoryName[]               = L"RedSalamander";
constexpr wchar_t kSettingsDirectoryName[]              = L"Settings";
constexpr std::wstring_view kLegacyMonitorSettingsAppId = L"RedSalamanderMonitor";

constexpr size_t kMaxSettingsFileBytes = 16u * 1024u * 1024u; // 16 MiB safety limit

constexpr wchar_t kSettingsStoreSchemaFileName[] = L"SettingsStore.schema.json";
#ifdef ENABLE_TESTS
constexpr wchar_t kUnifiedTestRootEnvVar[]       = L"REDSALAMANDER_TEST_ROOT";
constexpr wchar_t kUnifiedTestRunIdEnvVar[]      = L"REDSALAMANDER_TEST_RUN_ID";
constexpr wchar_t kRunsDirName[]                 = L"runs";
constexpr wchar_t kScratchDirName[]              = L"scratch";
constexpr wchar_t kSettingsStoreScratchDirName[] = L"settings-store";
std::atomic_bool g_useFixedSettingsBackupTimestampForTest{false};
thread_local void (*g_afterMissingSettingsNameForTest)(const std::filesystem::path&) noexcept = nullptr;

[[nodiscard]] std::wstring GetEnvironmentString(std::wstring_view name) noexcept
{
    if (name.empty())
    {
        return {};
    }

    const std::wstring variableName(name);
    const DWORD required = GetEnvironmentVariableW(variableName.c_str(), nullptr, 0);
    if (required == 0)
    {
        return {};
    }

    std::wstring value(static_cast<size_t>(required), L'\0');
    const DWORD written = GetEnvironmentVariableW(variableName.c_str(), value.data(), required);
    if (written == 0 || written >= required)
    {
        return {};
    }

    value.resize(static_cast<size_t>(written));
    return value;
}

[[nodiscard]] bool IsSafeUnifiedTestRunId(std::wstring_view value) noexcept
{
    if (value.empty() || value.size() > 160u)
    {
        return false;
    }

    return std::all_of(value.begin(), value.end(), [](const wchar_t ch) noexcept {
        return (ch >= L'0' && ch <= L'9') || (ch >= L'A' && ch <= L'Z') || (ch >= L'a' && ch <= L'z') || ch == L'-' || ch == L'_';
    });
}

[[nodiscard]] std::filesystem::path NormalizeUnifiedTestRootPath(const std::filesystem::path& root) noexcept
{
    if (root.empty())
    {
        return {};
    }

    std::error_code ec;
    if (! root.is_absolute())
    {
        const std::filesystem::path absoluteRoot = std::filesystem::absolute(root, ec);
        if (! ec && ! absoluteRoot.empty())
        {
            return absoluteRoot.lexically_normal();
        }
    }

    return root.lexically_normal();
}

[[nodiscard]] std::filesystem::path GetUnifiedTestSettingsDirectoryPathFromEnvironment() noexcept
{
    const std::wstring rootText = GetEnvironmentString(kUnifiedTestRootEnvVar);
    const std::wstring runId    = GetEnvironmentString(kUnifiedTestRunIdEnvVar);
    if (rootText.empty() || ! IsSafeUnifiedTestRunId(runId))
    {
        return {};
    }

    const std::filesystem::path root = NormalizeUnifiedTestRootPath(std::filesystem::path(rootText));
    std::error_code ec;
    const std::filesystem::path repositoryRoot = Common::Testing::FindTestRepositoryRoot(ec);
    if (root.empty() || ec || repositoryRoot.empty() || ! Common::Testing::IsAuthorizedTestSandboxPath(root, repositoryRoot, false, ec))
    {
        return {};
    }

    return root / kRunsDirName / runId / kScratchDirName / kSettingsStoreScratchDirName / kCompanyDirectoryName / kSettingsDirectoryName;
}
#endif

[[nodiscard]] std::filesystem::path GetShippedSettingsStoreSchemaPath() noexcept
{
    wil::unique_cotaskmem_string modulePath = wil::GetModuleFileNameW();
    if (! modulePath)
    {
        return {};
    }

    std::filesystem::path exePath(modulePath.get());
    if (exePath.empty())
    {
        return {};
    }

    return exePath.parent_path() / kSettingsStoreSchemaFileName;
}

void StripUtf8BomInPlace(std::string& text) noexcept
{
    if (text.size() < 3u)
    {
        return;
    }

    if (static_cast<unsigned char>(text[0]) == 0xEFu && static_cast<unsigned char>(text[1]) == 0xBBu && static_cast<unsigned char>(text[2]) == 0xBFu)
    {
        text.erase(0, 3);
    }
}

// Settings store schema is shipped as `SettingsStore.schema.json` next to the executable.
// Source of truth: `Specs/SettingsStore.schema.json`.

std::wstring Utf16FromUtf8(std::string_view text) noexcept
{
    return Common::Strings::Utf16FromUtf8StrictOrEmpty(text);
}

std::string Utf8FromUtf16(std::wstring_view text) noexcept
{
    return Common::Strings::Utf8FromUtf16StrictOrEmpty(text);
}

[[nodiscard]] wchar_t ToLower(wchar_t ch) noexcept
{
    return static_cast<wchar_t>(std::towlower(static_cast<wint_t>(ch)));
}

[[nodiscard]] std::wstring NormalizeFileActionIdKey(std::wstring_view text)
{
    std::wstring normalized(text);
    std::transform(normalized.begin(), normalized.end(), normalized.begin(), [](wchar_t ch) noexcept { return ToLower(ch); });
    return normalized;
}

std::wstring_view DescribeJsonReadError(yyjson_read_code code) noexcept
{
    switch (code)
    {
        case YYJSON_READ_ERROR_INVALID_PARAMETER: return L"Invalid parameter (NULL input or zero length)";
        case YYJSON_READ_ERROR_MEMORY_ALLOCATION: return L"Memory allocation failed";
        case YYJSON_READ_ERROR_EMPTY_CONTENT: return L"Input JSON string is empty";
        case YYJSON_READ_ERROR_UNEXPECTED_CONTENT: return L"Unexpected content after document";
        case YYJSON_READ_ERROR_UNEXPECTED_END: return L"Unexpected end of input";
        case YYJSON_READ_ERROR_UNEXPECTED_CHARACTER: return L"Unexpected character inside document";
        case YYJSON_READ_ERROR_JSON_STRUCTURE: return L"Invalid JSON structure";
        case YYJSON_READ_ERROR_INVALID_COMMENT: return L"Invalid comment";
        case YYJSON_READ_ERROR_INVALID_NUMBER: return L"Invalid number";
        case YYJSON_READ_ERROR_INVALID_STRING: return L"Invalid string";
        case YYJSON_READ_ERROR_LITERAL: return L"Invalid JSON literal";
        case YYJSON_READ_ERROR_FILE_OPEN: return L"Failed to open file";
        case YYJSON_READ_ERROR_FILE_READ: return L"Failed to read file";
        case YYJSON_READ_ERROR_MORE: return L"Incomplete input (more data expected)";
        default: return L"Unknown parse error";
    }
}

void LogJsonParseError(const wchar_t* context, const std::filesystem::path& path, const yyjson_read_err& err) noexcept
{
    const std::wstring message   = (err.msg && err.msg[0] != '\0') ? Utf16FromUtf8(err.msg) : std::wstring{};
    const std::wstring_view desc = DescribeJsonReadError(static_cast<yyjson_read_code>(err.code));

    std::wstring details;
    if (! desc.empty())
    {
        details.assign(desc);
    }
    if (! message.empty())
    {
        if (! details.empty())
        {
            details.append(L"; ");
        }
        details.append(message);
    }

    if (details.empty())
    {
        Debug::Error(L"Failed to parse {} '{}' (code {}, pos {})", context, path.c_str(), err.code, err.pos);
    }
    else
    {
        Debug::Error(L"Failed to parse {} '{}' (code {}, pos {}): '{}'", context, path.c_str(), err.code, err.pos, details.c_str());
    }
}

bool TryHexNibble(char c, uint8_t& out) noexcept
{
    if (c >= '0' && c <= '9')
    {
        out = static_cast<uint8_t>(c - '0');
        return true;
    }
    if (c >= 'a' && c <= 'f')
    {
        out = static_cast<uint8_t>(10 + (c - 'a'));
        return true;
    }
    if (c >= 'A' && c <= 'F')
    {
        out = static_cast<uint8_t>(10 + (c - 'A'));
        return true;
    }
    return false;
}

bool TryHexByte(std::string_view text, size_t offset, uint8_t& out) noexcept
{
    if (offset + 2 > text.size())
    {
        return false;
    }

    uint8_t hi = 0;
    uint8_t lo = 0;
    if (! TryHexNibble(text[offset], hi))
    {
        return false;
    }
    if (! TryHexNibble(text[offset + 1], lo))
    {
        return false;
    }
    out = static_cast<uint8_t>((hi << 4) | lo);
    return true;
}

bool TryParseColorUtf8(std::string_view text, uint32_t& argb) noexcept
{
    if (text.size() != 7 && text.size() != 9)
    {
        return false;
    }
    if (text[0] != '#')
    {
        return false;
    }

    uint8_t a  = 0xFF;
    size_t pos = 1;
    if (text.size() == 9)
    {
        if (! TryHexByte(text, pos, a))
        {
            return false;
        }
        pos += 2;
    }

    uint8_t r = 0;
    uint8_t g = 0;
    uint8_t b = 0;
    if (! TryHexByte(text, pos, r))
    {
        return false;
    }
    pos += 2;
    if (! TryHexByte(text, pos, g))
    {
        return false;
    }
    pos += 2;
    if (! TryHexByte(text, pos, b))
    {
        return false;
    }

    argb = (static_cast<uint32_t>(a) << 24) | (static_cast<uint32_t>(r) << 16) | (static_cast<uint32_t>(g) << 8) | static_cast<uint32_t>(b);
    return true;
}

std::wstring MakeUtcTimestamp() noexcept
{
#ifdef ENABLE_TESTS
    if (g_useFixedSettingsBackupTimestampForTest.load(std::memory_order_acquire))
    {
        return L"20000101T000000Z";
    }
#endif

    SYSTEMTIME st{};
    GetSystemTime(&st);
    return std::format(L"{:04}{:02}{:02}T{:02}{:02}{:02}Z", st.wYear, st.wMonth, st.wDay, st.wHour, st.wMinute, st.wSecond);
}

[[nodiscard]] std::filesystem::path FormatBackupCandidatePath(const std::filesystem::path& settingsPath, std::wstring_view stamp, int attempt) noexcept
{
    const std::wstring baseName   = settingsPath.filename().wstring();
    const std::wstring backupName = attempt == 0 ? std::format(L"{}.bad.{}", baseName, stamp) : std::format(L"{}.bad.{}.{}", baseName, stamp, attempt);
    return settingsPath.parent_path() / backupName;
}

[[nodiscard]] HRESULT RejectDirectoryOrReparsePoint(HANDLE file) noexcept
{
    if (! file || file == INVALID_HANDLE_VALUE)
    {
        return E_INVALIDARG;
    }

    FILE_ATTRIBUTE_TAG_INFO attributes{};
    if (GetFileInformationByHandleEx(file, FileAttributeTagInfo, &attributes, sizeof(attributes)) == FALSE)
    {
        const DWORD error = GetLastError();
        return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_READ_FAULT : error);
    }
    if ((attributes.FileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0u)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }
    return S_OK;
}

[[nodiscard]] HRESULT GetFileStampByHandle(HANDLE file, Common::Settings::SettingsFileStamp& out) noexcept;

HRESULT ReadFileBytes(const std::filesystem::path& path,
                      std::string& out,
                      std::optional<Common::Settings::SettingsFileStamp>* sourceStamp = nullptr,
                      wil::unique_hfile* sourceFile                                   = nullptr,
                      bool* sourceExists                                              = nullptr) noexcept
{
    out.clear();
    if (sourceStamp)
    {
        sourceStamp->reset();
    }
    if (sourceFile)
    {
        sourceFile->reset();
    }
    if (sourceExists)
    {
        *sourceExists = false;
    }

    const std::wstring extendedPath = Common::Paths::ToExtendedWin32Path(path.native());
    // Ordinary readers are allowed to keep the file open without FILE_SHARE_DELETE.
    // Requesting DELETE for every valid load would turn those compatible readers into
    // spurious load failures. Recovery acquires a separate delete-capable handle and
    // proves that it names this retained read handle's exact file identity.
    constexpr DWORD desiredAccess = GENERIC_READ;
    constexpr DWORD openFlags     = FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS;
    wil::unique_hfile file(
        CreateFileW(extendedPath.c_str(), desiredAccess, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, openFlags, nullptr));
    if (! file)
    {
        const DWORD openError = GetLastError();
        if (sourceExists)
        {
            const DWORD attributes     = GetFileAttributesW(extendedPath.c_str());
            const DWORD attributeError = attributes == INVALID_FILE_ATTRIBUTES ? GetLastError() : ERROR_SUCCESS;
            *sourceExists = attributes != INVALID_FILE_ATTRIBUTES || (attributeError != ERROR_FILE_NOT_FOUND && attributeError != ERROR_PATH_NOT_FOUND);
        }
        SetLastError(openError);
        Debug::ErrorWithLastError(L"Failed to open file '{}'", path.c_str());
        return HRESULT_FROM_WIN32(openError == ERROR_SUCCESS ? ERROR_OPEN_FAILED : openError);
    }
    if (sourceExists)
    {
        *sourceExists = true;
    }
    if (const HRESULT regularHr = RejectDirectoryOrReparsePoint(file.get()); FAILED(regularHr))
    {
        Debug::Error(L"Settings path '{}' is a directory or reparse point and will not be followed.", path.c_str());
        return regularHr;
    }
    const auto preserveSourceFile = wil::scope_exit([&]() noexcept
    {
        if (sourceFile)
        {
            *sourceFile = std::move(file);
        }
    });
    LARGE_INTEGER size{};
    if (! GetFileSizeEx(file.get(), &size))
    {
        auto lastError = Debug::ErrorWithLastError(L"Failed to get size of file '{}'", path.c_str());
        return HRESULT_FROM_WIN32(lastError);
    }

    if (size.QuadPart < 0 || static_cast<uint64_t>(size.QuadPart) > kMaxSettingsFileBytes)
    {
        Debug::Error(L"File '{}' has invalid size {}", path.c_str(), size.QuadPart);
        return HRESULT_FROM_WIN32(ERROR_FILE_INVALID);
    }

    Common::Settings::SettingsFileStamp initialStamp{};
    if (sourceStamp)
    {
        const HRESULT stampHr = GetFileStampByHandle(file.get(), initialStamp);
        if (FAILED(stampHr))
        {
            return stampHr;
        }
        if (initialStamp.fileSize != static_cast<uint64_t>(size.QuadPart))
        {
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
    }

    const size_t length = static_cast<size_t>(size.QuadPart);
    out.resize(length);

    size_t totalRead = 0;
    while (totalRead < length)
    {
        DWORD chunkRead    = 0;
        const DWORD toRead = static_cast<DWORD>(std::min<size_t>(length - totalRead, static_cast<size_t>(std::numeric_limits<DWORD>::max())));
        if (! ReadFile(file.get(), out.data() + totalRead, toRead, &chunkRead, nullptr))
        {
            auto lastError = Debug::ErrorWithLastError(L"Failed to read file '{}'", path.c_str());
            return HRESULT_FROM_WIN32(lastError);
        }
        if (chunkRead == 0)
        {
            break;
        }
        totalRead += static_cast<size_t>(chunkRead);
    }

    if (totalRead != length)
    {
        Debug::Error(L"Failed to read complete settings file '{}'", path.c_str());
        return HRESULT_FROM_WIN32(ERROR_READ_FAULT);
    }

    if (sourceStamp)
    {
        Common::Settings::SettingsFileStamp stamp{};
        const HRESULT stampHr = GetFileStampByHandle(file.get(), stamp);
        if (FAILED(stampHr))
        {
            Debug::Error(L"Failed to capture settings source identity for '{}' (hr=0x{:08X})", path.c_str(), static_cast<unsigned long>(stampHr));
            return stampHr;
        }
        if (stamp != initialStamp)
        {
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
        *sourceStamp = stamp;
    }

    return S_OK;
}

[[nodiscard]] HRESULT GetFileStampByHandle(HANDLE file, Common::Settings::SettingsFileStamp& out) noexcept
{
    out = Common::Settings::SettingsFileStamp{};
    if (! file || file == INVALID_HANDLE_VALUE)
    {
        return E_INVALIDARG;
    }

    BY_HANDLE_FILE_INFORMATION info{};
    if (! GetFileInformationByHandle(file, &info))
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }

    ULARGE_INTEGER lastWrite{};
    lastWrite.LowPart  = info.ftLastWriteTime.dwLowDateTime;
    lastWrite.HighPart = info.ftLastWriteTime.dwHighDateTime;

    ULARGE_INTEGER fileSize{};
    fileSize.LowPart  = info.nFileSizeLow;
    fileSize.HighPart = info.nFileSizeHigh;

    out.volumeSerialNumber = info.dwVolumeSerialNumber;
    out.fileIndexHigh      = info.nFileIndexHigh;
    out.fileIndexLow       = info.nFileIndexLow;
    out.lastWriteTime      = lastWrite.QuadPart;
    out.fileSize           = fileSize.QuadPart;
    return S_OK;
}

[[nodiscard]] Common::Settings::SettingsFileStamp FileStampFromInformation(const BY_HANDLE_FILE_INFORMATION& info) noexcept
{
    ULARGE_INTEGER lastWrite{};
    lastWrite.LowPart  = info.ftLastWriteTime.dwLowDateTime;
    lastWrite.HighPart = info.ftLastWriteTime.dwHighDateTime;

    ULARGE_INTEGER fileSize{};
    fileSize.LowPart  = info.nFileSizeLow;
    fileSize.HighPart = info.nFileSizeHigh;

    return {
        .volumeSerialNumber = info.dwVolumeSerialNumber,
        .fileIndexHigh      = info.nFileIndexHigh,
        .fileIndexLow       = info.nFileIndexLow,
        .lastWriteTime      = lastWrite.QuadPart,
        .fileSize           = fileSize.QuadPart,
    };
}

class SettingsCommitLock final
{
public:
    SettingsCommitLock()                                     = default;
    SettingsCommitLock(const SettingsCommitLock&)            = delete;
    SettingsCommitLock(SettingsCommitLock&&)                 = delete;
    SettingsCommitLock& operator=(const SettingsCommitLock&) = delete;
    SettingsCommitLock& operator=(SettingsCommitLock&&)      = delete;

    void Release() noexcept
    {
        _file.reset();
    }

    [[nodiscard]] static HRESULT Acquire(const std::filesystem::path& settingsPath, SettingsCommitLock& out) noexcept
    {
        out._file.reset();
        std::filesystem::path lockPath = settingsPath;
        lockPath += L".lock";

        const std::wstring extendedLockPath = Common::Paths::ToExtendedWin32Path(lockPath.native());
        wil::unique_hfile file(CreateFileW(extendedLockPath.c_str(),
                                           GENERIC_READ | GENERIC_WRITE,
                                           FILE_SHARE_READ | FILE_SHARE_WRITE,
                                           nullptr,
                                           OPEN_ALWAYS,
                                           FILE_ATTRIBUTE_HIDDEN | FILE_FLAG_OPEN_REPARSE_POINT,
                                           nullptr));
        if (! file)
        {
            const DWORD error = GetLastError();
            return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_OPEN_FAILED : error);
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

        OVERLAPPED overlapped{};
        constexpr ULONGLONG kTimeoutMs = 5000u;
        const ULONGLONG startedAt      = GetTickCount64();
        for (;;)
        {
            if (LockFileEx(file.get(), LOCKFILE_EXCLUSIVE_LOCK | LOCKFILE_FAIL_IMMEDIATELY, 0u, MAXDWORD, MAXDWORD, &overlapped) != FALSE)
            {
                out._file = std::move(file);
                return S_OK;
            }

            const DWORD error = GetLastError();
            if (error != ERROR_LOCK_VIOLATION && error != ERROR_IO_PENDING)
            {
                return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_LOCK_FAILED : error);
            }
            if (GetTickCount64() - startedAt >= kTimeoutMs)
            {
                return HRESULT_FROM_WIN32(ERROR_TIMEOUT);
            }
            Sleep(10u);
        }
    }

private:
    // Closing the handle releases every byte-range lock owned by it.
    wil::unique_hfile _file;
};

// The record is versioned and carries no paths. Its GUID names one sibling of the current profile.
struct SettingsSaveRecord
{
    std::array<char, 8> signature{'R', 'S', 'S', 'A', 'V', 'E', '1', '\n'};
    GUID backupId{};
    FILE_ID_INFO previousIdentity{};
    int64_t previousWriteTime = 0;
    int64_t previousSize      = 0;
};
static_assert(sizeof(SettingsSaveRecord) == 64u);

// S_OK is observed presence. Query failures do not grant authority to recover or retire a record.
[[nodiscard]] HRESULT ProbeSettingsFileName(const std::filesystem::path& path) noexcept
{
    const auto extendedPath = Common::Paths::ToExtendedWin32Path(path.native());
    if (GetFileAttributesW(extendedPath.c_str()) != INVALID_FILE_ATTRIBUTES)
    {
        return S_OK;
    }
    const DWORD error = GetLastError();
    return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND ? S_FALSE : HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_READ_FAULT : error);
}

[[nodiscard]] bool IsSettingsFileMissing(const std::filesystem::path& path) noexcept
{
    return ProbeSettingsFileName(path) == S_FALSE;
}

[[nodiscard]] std::filesystem::path SettingsSaveRecordPath(const std::filesystem::path& target) noexcept
{
    auto path = target;
    path += L".save-pending";
    return path;
}

[[nodiscard]] std::filesystem::path SettingsSaveBackupPath(const std::filesystem::path& target, const GUID& id) noexcept
{
    std::array<wchar_t, 40u> text{};
    if (StringFromGUID2(id, text.data(), static_cast<int>(text.size())) <= 0)
    {
        return {};
    }
    auto path = target;
    path += std::format(L".save-previous-{}.bak", text.data());
    return path;
}

HRESULT RetireSettingsSaveRecord(HANDLE file, const std::filesystem::path& recordPath) noexcept
{
    const HRESULT retireHr = Common::Files::LocalFileTransaction::RetireBoundFile(file);
    if (FAILED(retireHr))
    {
        Debug::Warning(L"Could not retire interrupted settings save record '{}' (hr=0x{:08X})", recordPath.c_str(), static_cast<unsigned long>(retireHr));
    }
    return retireHr;
}

// Requires the profile commit lock. Only the exact recorded file can fill a vacant canonical name.
[[nodiscard]] HRESULT RecoverInterruptedSettingsSave(const std::filesystem::path& target, std::filesystem::path* outRetainedBackup = nullptr) noexcept
{
    if (outRetainedBackup)
    {
        outRetainedBackup->clear();
    }
    const auto recordPath     = SettingsSaveRecordPath(target);
    const auto extendedRecord = Common::Paths::ToExtendedWin32Path(recordPath.native());
    constexpr DWORD noFollow  = FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS;
    wil::unique_hfile record(CreateFileW(extendedRecord.c_str(), GENERIC_READ | DELETE, FILE_SHARE_READ, nullptr, OPEN_EXISTING, noFollow, nullptr));
    if (! record)
    {
        const DWORD error = GetLastError();
        return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND ? S_FALSE
                                                                              : HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_OPEN_FAILED : error);
    }

    Common::Files::LocalFileVersion recordVersion{};
    HRESULT hr = Common::Files::QueryLocalFileVersion(record.get(), recordVersion);
    if (FAILED(hr))
    {
        return hr;
    }
    SettingsSaveRecord saved{};
    if (recordVersion.size != static_cast<int64_t>(sizeof(saved)))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    hr = Common::HandleIo::ReadExact(record.get(), std::as_writable_bytes(std::span(&saved, 1u)));
    if (FAILED(hr))
    {
        return hr;
    }
    if (saved.signature != SettingsSaveRecord{}.signature || saved.previousSize < 0)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    const auto backupPath = SettingsSaveBackupPath(target, saved.backupId);
    if (backupPath.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    const HRESULT targetState = ProbeSettingsFileName(target);
    if (FAILED(targetState))
    {
        return targetState;
    }
    if (targetState == S_OK)
    {
        // This also handles a stop before displacement or immediately after publication.
        // Preserve any recovery file when the canonical name already belongs to a writer,
        // and keep the pending record until recovery can attribute and report it.
        const HRESULT backupProbe = ProbeSettingsFileName(backupPath);
        if (FAILED(backupProbe))
        {
            return backupProbe;
        }
        if (backupProbe == S_OK)
        {
            Debug::Warning(
                L"An interrupted settings save kept its recovery file at '{}'; the canonical file remains at '{}'.", backupPath.c_str(), target.c_str());
            if (! outRetainedBackup)
            {
                return S_FALSE;
            }
            *outRetainedBackup = backupPath;
        }
        std::ignore = RetireSettingsSaveRecord(record.get(), recordPath);
        return S_FALSE;
    }

    const auto extendedBackup = Common::Paths::ToExtendedWin32Path(backupPath.native());
    wil::unique_hfile backup(CreateFileW(extendedBackup.c_str(), FILE_READ_ATTRIBUTES | DELETE, FILE_SHARE_READ, nullptr, OPEN_EXISTING, noFollow, nullptr));
    if (! backup)
    {
        const DWORD error = GetLastError();
        return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_OPEN_FAILED : error);
    }

    Common::Files::LocalFileVersion previous{};
    hr = Common::Files::QueryLocalFileVersion(backup.get(), previous);
    if (FAILED(hr))
    {
        return hr;
    }
    // A rename changes metadata time. Compare the persistent identity and the data stamp.
    if (previous.identity.VolumeSerialNumber != saved.previousIdentity.VolumeSerialNumber ||
        std::memcmp(previous.identity.FileId.Identifier, saved.previousIdentity.FileId.Identifier, sizeof(previous.identity.FileId.Identifier)) != 0 ||
        previous.writeTime != saved.previousWriteTime || previous.size != saved.previousSize)
    {
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }

    hr = Common::Files::LocalFileTransaction::RestoreBoundFileIfFree(backup.get(), target);
    if (hr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH))
    {
        Debug::Warning(L"A settings file appeared at '{}' during restart recovery; the previous file remains at '{}'.", target.c_str(), backupPath.c_str());
        if (outRetainedBackup)
        {
            *outRetainedBackup = backupPath;
            std::ignore        = RetireSettingsSaveRecord(record.get(), recordPath);
        }
        return S_FALSE;
    }
    if (FAILED(hr))
    {
        return hr;
    }

    std::ignore = RetireSettingsSaveRecord(record.get(), recordPath);
    Debug::Warning(L"Restored the previous settings at '{}' after an interrupted save.", target.c_str());
    return S_OK;
}

[[nodiscard]] HRESULT TryGetFileStampForPath(const std::filesystem::path& path, std::optional<Common::Settings::SettingsFileStamp>& out) noexcept
{
    out.reset();
    const std::wstring extendedPath = Common::Paths::ToExtendedWin32Path(path.native());
    constexpr DWORD openFlags       = FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS;
    wil::unique_hfile file(CreateFileW(
        extendedPath.c_str(), FILE_READ_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, openFlags, nullptr));
    if (! file)
    {
        const DWORD error = GetLastError();
        if (error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND)
        {
            return S_FALSE;
        }
        return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_OPEN_FAILED : error);
    }

    if (const HRESULT regularHr = RejectDirectoryOrReparsePoint(file.get()); FAILED(regularHr))
    {
        return regularHr;
    }

    Common::Settings::SettingsFileStamp stamp{};
    const HRESULT stampHr = GetFileStampByHandle(file.get(), stamp);
    if (FAILED(stampHr))
    {
        return stampHr;
    }
    out = stamp;
    return S_OK;
}

[[nodiscard]] HRESULT SnapshotDiagnosedSettingsFile(const std::filesystem::path& settingsPath,
                                                    HANDLE diagnosedFile,
                                                    const Common::Settings::SettingsFileStamp& diagnosedStamp,
                                                    std::filesystem::path& backupPath) noexcept
{
    backupPath.clear();
    if (diagnosedStamp.fileSize > kMaxSettingsFileBytes || diagnosedStamp.fileSize > (std::numeric_limits<size_t>::max)())
    {
        return HRESULT_FROM_WIN32(ERROR_FILE_TOO_LARGE);
    }

    HRESULT hr = Common::HandleIo::Rewind(diagnosedFile);
    if (FAILED(hr))
    {
        return hr;
    }

    std::vector<std::byte> bytes(static_cast<size_t>(diagnosedStamp.fileSize));
    hr = Common::HandleIo::ReadExact(diagnosedFile, std::span<std::byte>(bytes));
    if (FAILED(hr))
    {
        return hr;
    }

    const std::wstring stamp         = MakeUtcTimestamp();
    constexpr int kMaxBackupAttempts = 100;
    for (int attempt = 0; attempt < kMaxBackupAttempts; ++attempt)
    {
        const std::filesystem::path candidate = FormatBackupCandidatePath(settingsPath, stamp, attempt);
        Common::Files::LocalFileTransaction transaction;
        hr = Common::Files::LocalFileTransaction::Create(candidate, Common::Files::ExistingTargetPolicy::FailIfExists, true, transaction);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = transaction.Write(std::span<const std::byte>(bytes));
        if (FAILED(hr))
        {
            return hr;
        }
        hr = transaction.Commit(diagnosedStamp.fileSize);
        if (SUCCEEDED(hr))
        {
            backupPath = candidate;
            return S_OK;
        }
        if (hr != HRESULT_FROM_WIN32(ERROR_FILE_EXISTS) && hr != HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) && hr != HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH))
        {
            return hr;
        }
    }

    return HRESULT_FROM_WIN32(ERROR_CANNOT_MAKE);
}

[[nodiscard]] HRESULT BackupSettingsFileGuarded(const std::filesystem::path& path,
                                                const std::optional<Common::Settings::SettingsFileStamp>& expectedStamp,
                                                HANDLE diagnosedFile,
                                                std::filesystem::path& backupPath) noexcept
{
    backupPath.clear();
    if (! expectedStamp.has_value() || diagnosedFile == nullptr || diagnosedFile == INVALID_HANDLE_VALUE)
    {
        return E_INVALIDARG;
    }

    SettingsCommitLock commitLock;
    HRESULT hr = SettingsCommitLock::Acquire(path, commitLock);
    if (FAILED(hr))
    {
        return hr;
    }

    if (! IsSettingsFileMissing(SettingsSaveRecordPath(path)))
    {
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }

    hr = RejectDirectoryOrReparsePoint(diagnosedFile);
    if (FAILED(hr))
    {
        return hr;
    }

    Common::Settings::SettingsFileStamp diagnosedStamp{};
    hr = GetFileStampByHandle(diagnosedFile, diagnosedStamp);
    if (FAILED(hr))
    {
        return hr;
    }
    if (diagnosedStamp != expectedStamp.value())
    {
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }

    const std::wstring extendedPath = Common::Paths::ToExtendedWin32Path(path.native());
    constexpr DWORD openFlags       = FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS;
    wil::unique_hfile renameFile(CreateFileW(extendedPath.c_str(), FILE_READ_ATTRIBUTES | DELETE, FILE_SHARE_READ, nullptr, OPEN_EXISTING, openFlags, nullptr));
    if (! renameFile)
    {
        const DWORD error = GetLastError();
        if (error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND)
        {
            // The diagnosed handle can remain valid after the canonical name is
            // deleted. Force the caller through its one bounded resolve/reload so
            // missing-target persistence semantics are established truthfully.
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
        return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_OPEN_FAILED : error);
    }

    hr = RejectDirectoryOrReparsePoint(renameFile.get());
    if (FAILED(hr))
    {
        return hr;
    }

    Common::Settings::SettingsFileStamp renameStamp{};
    hr = GetFileStampByHandle(renameFile.get(), renameStamp);
    if (FAILED(hr))
    {
        return hr;
    }
    if (renameStamp != diagnosedStamp)
    {
        std::filesystem::path displacedBackup;
        hr = SnapshotDiagnosedSettingsFile(path, diagnosedFile, diagnosedStamp, displacedBackup);
        if (FAILED(hr))
        {
            return hr;
        }
        backupPath = std::move(displacedBackup);
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }

    const std::wstring stamp         = MakeUtcTimestamp();
    constexpr int kMaxBackupAttempts = 100;
    std::filesystem::path chosenBackup;
    for (int attempt = 0; attempt < kMaxBackupAttempts; ++attempt)
    {
        const std::filesystem::path candidate = FormatBackupCandidatePath(path, stamp, attempt);
        const HRESULT renameHr                = Common::Files::LocalFileTransaction::RenameBoundFileIfFree(renameFile.get(), candidate);
        if (SUCCEEDED(renameHr))
        {
            chosenBackup = candidate;
            break;
        }
        if (renameHr != HRESULT_FROM_WIN32(ERROR_FILE_EXISTS) && renameHr != HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS))
        {
            Debug::Error(L"Failed to back up the diagnosed settings file from '{}' to '{}' (hr=0x{:08X})",
                         path.c_str(),
                         candidate.c_str(),
                         static_cast<unsigned long>(renameHr));
            return renameHr;
        }
    }
    if (chosenBackup.empty())
    {
        Debug::Error(L"Exhausted all {} unique backup filenames for '{}'", kMaxBackupAttempts, path.c_str());
        return HRESULT_FROM_WIN32(ERROR_CANNOT_MAKE);
    }

    backupPath = std::move(chosenBackup);
    std::optional<Common::Settings::SettingsFileStamp> currentStamp;
    hr = TryGetFileStampForPath(path, currentStamp);
    if (FAILED(hr) && hr != HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED))
    {
        return hr;
    }
    if (hr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED))
    {
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }
    // A replacement may have won between diagnosis and handle-based rename. The
    // exact bad revision is already preserved; force the caller to reload the
    // now-canonical path rather than publishing defaults over it.
    return currentStamp.has_value() ? HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) : S_OK;
}

HRESULT WriteFileBytesAtomic(const std::filesystem::path& path,
                             std::string_view bytes,
                             const std::optional<Common::Settings::SettingsFileStamp>* expectedStamp = nullptr,
                             Common::Settings::SettingsFileStamp* writtenStamp                       = nullptr,
                             std::filesystem::path* outRetainedBackup                                = nullptr) noexcept
{
    if (writtenStamp)
    {
        *writtenStamp = Common::Settings::SettingsFileStamp{};
    }
    if (outRetainedBackup)
    {
        outRetainedBackup->clear();
    }

    const bool createOnly   = expectedStamp && ! expectedStamp->has_value();
    const auto targetPolicy = createOnly ? Common::Files::ExistingTargetPolicy::FailIfExists : Common::Files::ExistingTargetPolicy::Replace;
    Common::Files::LocalFileTransaction transaction;
    const auto prefix = expectedStamp ? path.filename().wstring() + L".save-stage-" : std::wstring(L".$rs-transaction-");
    HRESULT hr        = Common::Files::LocalFileTransaction::Create(path, targetPolicy, true, transaction, prefix);
    if (FAILED(hr))
    {
        return createOnly && hr == HRESULT_FROM_WIN32(ERROR_FILE_EXISTS) ? HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) : hr;
    }
    hr = transaction.Write(bytes);
    if (FAILED(hr))
    {
        return hr;
    }
    if (! expectedStamp)
    {
        return transaction.Commit(bytes.size()); // Generated schema, with no user-settings version.
    }

    SettingsCommitLock commitLock;
    hr = SettingsCommitLock::Acquire(path, commitLock);
    if (FAILED(hr))
    {
        return hr;
    }
    const auto recordPath = SettingsSaveRecordPath(transaction.TargetPath());
    if (! IsSettingsFileMissing(recordPath))
    {
        // A prior save needs cold recovery. In particular, a vacant name is not new here.
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }

    std::optional<Common::Files::LocalFileVersion> acceptedVersion;
    std::filesystem::path backupPath;
    struct PendingSave
    {
        PendingSave(const std::filesystem::path& pendingPath, const std::optional<Common::Settings::SettingsFileStamp>& acceptedStamp) noexcept
            : recordPath(pendingPath),
              expected(acceptedStamp)
        {
        }

        PendingSave(const PendingSave&)            = delete;
        PendingSave(PendingSave&&)                 = delete;
        PendingSave& operator=(const PendingSave&) = delete;
        PendingSave& operator=(PendingSave&&)      = delete;

        const std::filesystem::path& recordPath;
        const std::optional<Common::Settings::SettingsFileStamp>& expected;
        SettingsSaveRecord record;
        wil::unique_hfile file;
    };
    PendingSave pending(recordPath, *expectedStamp);
    BY_HANDLE_FILE_INFORMATION committedInformation{};
    Common::Files::GuardedReplacementOptions options{.committedInformation = writtenStamp ? &committedInformation : nullptr};
    if (! createOnly)
    {
        hr = Common::Files::ObserveLocalFileDestination(transaction.TargetPath(), acceptedVersion);
        if (FAILED(hr) || ! acceptedVersion.has_value())
        {
            return FAILED(hr) ? hr : HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
        hr = CoCreateGuid(&pending.record.backupId);
        if (FAILED(hr))
        {
            return hr;
        }
        backupPath = SettingsSaveBackupPath(transaction.TargetPath(), pending.record.backupId);
        if (backupPath.empty())
        {
            return E_FAIL;
        }
        options.backupPath    = &backupPath;
        options.context       = &pending;
        options.prepareBackup = [](void* context, HANDLE original, const Common::Files::LocalFileVersion& accepted) noexcept -> HRESULT
        {
            auto& save = *static_cast<PendingSave*>(context);
            Common::Settings::SettingsFileStamp currentStamp{};
            const HRESULT stampHr = GetFileStampByHandle(original, currentStamp);
            if (FAILED(stampHr))
            {
                return stampHr;
            }
            if (currentStamp != *save.expected)
            {
                return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
            }

            save.record.previousIdentity  = accepted.identity;
            save.record.previousWriteTime = accepted.writeTime;
            save.record.previousSize      = accepted.size;
            Common::Files::LocalFileTransaction recordWrite;
            const HRESULT createHr =
                Common::Files::LocalFileTransaction::Create(save.recordPath, Common::Files::ExistingTargetPolicy::FailIfExists, false, recordWrite);
            if (FAILED(createHr))
            {
                return createHr;
            }
            const HRESULT writeHr = recordWrite.Write(&save.record, sizeof(save.record));
            if (FAILED(writeHr))
            {
                return writeHr;
            }
            return recordWrite.Commit(sizeof(save.record), nullptr, std::addressof(save.file));
        };
    }

    std::filesystem::path retainedBackup;
    hr = transaction.CommitGuarded(acceptedVersion, retainedBackup, bytes.size(), nullptr, options);
    if (pending.file && retainedBackup.empty())
    {
        std::ignore = RetireSettingsSaveRecord(pending.file.get(), recordPath);
    }
    if (! retainedBackup.empty())
    {
        const std::filesystem::path reportedBackup =
            ! backupPath.empty() && Common::Paths::NormalizedWindowsPathEqualsNoCase(retainedBackup.native(), backupPath.native())
                ? SettingsSaveBackupPath(path, pending.record.backupId)
                : retainedBackup;
        Debug::Warning(L"Settings save retained the previous file at '{}' (hr=0x{:08X}).", reportedBackup.c_str(), static_cast<unsigned long>(hr));
        if (outRetainedBackup)
        {
            *outRetainedBackup = reportedBackup;
        }
    }
    if (SUCCEEDED(hr) && writtenStamp)
    {
        *writtenStamp = FileStampFromInformation(committedInformation);
    }
    return hr;
}

bool GetBool(yyjson_val* obj, const char* key, bool& out) noexcept
{
    yyjson_val* v = yyjson_obj_get(obj, key);
    if (! v || ! yyjson_is_bool(v))
    {
        Debug::Error(L"Expected boolean value for key '{}'", Utf16FromUtf8(key).c_str());
        return false;
    }
    out = yyjson_get_bool(v);
    return true;
}

bool GetUInt32(yyjson_val* obj, const char* key, uint32_t& out) noexcept
{
    yyjson_val* v = yyjson_obj_get(obj, key);
    if (! v || ! yyjson_is_uint(v))
    {
        Debug::Error(L"Expected unsigned integer value for key '{}'", Utf16FromUtf8(key).c_str());
        return false;
    }
    const uint64_t value = yyjson_get_uint(v);
    if (value > (std::numeric_limits<uint32_t>::max)())
    {
        Debug::Error(L"Unsigned integer value for key '{}' exceeds UINT32_MAX", Utf16FromUtf8(key).c_str());
        return false;
    }
    out = static_cast<uint32_t>(value);
    return true;
}

bool GetUInt64(yyjson_val* obj, const char* key, uint64_t& out) noexcept
{
    yyjson_val* v = yyjson_obj_get(obj, key);
    if (! v || ! yyjson_is_uint(v))
    {
        Debug::Error(L"Expected unsigned integer value for key '{}'", Utf16FromUtf8(key).c_str());
        return false;
    }
    out = yyjson_get_uint(v);
    return true;
}

bool IsAsciiSpace(char ch) noexcept
{
    return ch == ' ' || ch == '\t' || ch == '\n' || ch == '\r' || ch == '\f' || ch == '\v';
}

std::string_view TrimAscii(std::string_view text) noexcept
{
    while (! text.empty() && IsAsciiSpace(text.front()))
    {
        text.remove_prefix(1);
    }

    while (! text.empty() && IsAsciiSpace(text.back()))
    {
        text.remove_suffix(1);
    }

    return text;
}

char FoldAsciiCase(char ch) noexcept
{
    if (ch >= 'A' && ch <= 'Z')
    {
        return static_cast<char>(ch - 'A' + 'a');
    }
    return ch;
}

bool EqualsIgnoreAsciiCase(std::string_view a, std::string_view b) noexcept
{
    if (a.size() != b.size())
    {
        return false;
    }

    for (size_t i = 0; i < a.size(); ++i)
    {
        if (FoldAsciiCase(a[i]) != FoldAsciiCase(b[i]))
        {
            return false;
        }
    }

    return true;
}

std::string VkToStableName(uint32_t vk)
{
    const uint32_t clampedVk = vk & 0xFFu;

    if (clampedVk >= static_cast<uint32_t>(VK_F1) && clampedVk <= static_cast<uint32_t>(VK_F24))
    {
        const uint32_t number = clampedVk - static_cast<uint32_t>(VK_F1) + 1u;
        return std::format("F{}", number);
    }

    if ((clampedVk >= static_cast<uint32_t>('0') && clampedVk <= static_cast<uint32_t>('9')) ||
        (clampedVk >= static_cast<uint32_t>('A') && clampedVk <= static_cast<uint32_t>('Z')))
    {
        char buf[2]{};
        buf[0] = static_cast<char>(clampedVk);
        buf[1] = '\0';
        return std::string(buf);
    }

    switch (clampedVk)
    {
        case VK_BACK: return "Backspace";
        case VK_TAB: return "Tab";
        case VK_RETURN: return "Enter";
        case VK_SPACE: return "Space";
        case VK_PRIOR: return "PageUp";
        case VK_NEXT: return "PageDown";
        case VK_END: return "End";
        case VK_HOME: return "Home";
        case VK_LEFT: return "Left";
        case VK_UP: return "Up";
        case VK_RIGHT: return "Right";
        case VK_DOWN: return "Down";
        case VK_INSERT: return "Insert";
        case VK_DELETE: return "Delete";
        case VK_ESCAPE: return "Escape";
        case VK_ADD: return "NumpadPlus";
        case VK_SUBTRACT: return "NumpadMinus";
        case VK_NUMPAD0: return "Numpad0";
        case VK_APPS: return "Menu";
    }

    return std::format("VK_{:02X}", clampedVk);
}

bool TryParseVkFromText(std::string_view text, uint32_t& outVk) noexcept
{
    text = TrimAscii(text);
    if (text.empty())
    {
        return false;
    }

    if (text.size() == 1)
    {
        char ch = text[0];
        if (ch >= 'a' && ch <= 'z')
        {
            ch = static_cast<char>(ch - 'a' + 'A');
        }
        if ((ch >= '0' && ch <= '9') || (ch >= 'A' && ch <= 'Z'))
        {
            outVk = static_cast<uint32_t>(static_cast<unsigned char>(ch));
            return true;
        }
    }

    if (text.size() >= 2 && (text[0] == 'F' || text[0] == 'f'))
    {
        const std::string_view numberText = text.substr(1);
        uint32_t number                   = 0;
        const auto [ptr, ec]              = std::from_chars(numberText.data(), numberText.data() + numberText.size(), number);
        if (ec == std::errc{} && ptr == numberText.data() + numberText.size() && number >= 1u && number <= 24u)
        {
            outVk = static_cast<uint32_t>(VK_F1) + (number - 1u);
            return true;
        }
    }

    if (text.size() == 5 && (text[0] == 'V' || text[0] == 'v') && (text[1] == 'K' || text[1] == 'k') && text[2] == '_')
    {
        const std::string_view hexText = text.substr(3, 2);
        uint32_t vk                    = 0;
        const auto [ptr, ec]           = std::from_chars(hexText.data(), hexText.data() + hexText.size(), vk, 16);
        if (ec == std::errc{} && ptr == hexText.data() + hexText.size() && vk <= 0xFFu)
        {
            outVk = vk;
            return true;
        }
    }

    struct NamedVk
    {
        std::string_view name;
        uint32_t vk = 0;
    };

    constexpr std::array<NamedVk, 20> kNamedVks = {
        NamedVk{"Backspace", static_cast<uint32_t>(VK_BACK)},  NamedVk{"Tab", static_cast<uint32_t>(VK_TAB)},
        NamedVk{"Enter", static_cast<uint32_t>(VK_RETURN)},    NamedVk{"Return", static_cast<uint32_t>(VK_RETURN)},
        NamedVk{"Space", static_cast<uint32_t>(VK_SPACE)},     NamedVk{"PageUp", static_cast<uint32_t>(VK_PRIOR)},
        NamedVk{"PageDown", static_cast<uint32_t>(VK_NEXT)},   NamedVk{"End", static_cast<uint32_t>(VK_END)},
        NamedVk{"Home", static_cast<uint32_t>(VK_HOME)},       NamedVk{"Left", static_cast<uint32_t>(VK_LEFT)},
        NamedVk{"Up", static_cast<uint32_t>(VK_UP)},           NamedVk{"Right", static_cast<uint32_t>(VK_RIGHT)},
        NamedVk{"Down", static_cast<uint32_t>(VK_DOWN)},       NamedVk{"Insert", static_cast<uint32_t>(VK_INSERT)},
        NamedVk{"Delete", static_cast<uint32_t>(VK_DELETE)},   NamedVk{"Escape", static_cast<uint32_t>(VK_ESCAPE)},
        NamedVk{"NumpadPlus", static_cast<uint32_t>(VK_ADD)},  NamedVk{"NumpadMinus", static_cast<uint32_t>(VK_SUBTRACT)},
        NamedVk{"Numpad0", static_cast<uint32_t>(VK_NUMPAD0)}, NamedVk{"Menu", static_cast<uint32_t>(VK_APPS)},
    };

    for (const auto& item : kNamedVks)
    {
        if (EqualsIgnoreAsciiCase(text, item.name))
        {
            outVk = item.vk;
            return true;
        }
    }

    return false;
}

uint64_t MultiplyOrSaturate(uint64_t a, uint64_t b) noexcept
{
    if (a == 0 || b == 0)
    {
        return 0;
    }

    if (a > (std::numeric_limits<uint64_t>::max() / b))
    {
        return std::numeric_limits<uint64_t>::max();
    }

    return a * b;
}

bool TryParseByteSizeText(std::string_view text, uint64_t& outBytes) noexcept
{
    constexpr uint64_t kKiB = 1024ull;
    constexpr uint64_t kMiB = 1024ull * 1024ull;
    constexpr uint64_t kGiB = 1024ull * 1024ull * 1024ull;

    text = TrimAscii(text);
    if (text.empty())
    {
        return false;
    }

    uint64_t number   = 0;
    const char* begin = text.data();
    const char* end   = begin + text.size();

    const auto [ptr, ec] = std::from_chars(begin, end, number);
    if (ec != std::errc{})
    {
        return false;
    }

    std::string_view unit(ptr, static_cast<size_t>(end - ptr));
    unit = TrimAscii(unit);

    uint64_t multiplier = 0;
    if (unit.empty() || EqualsIgnoreAsciiCase(unit, "kb"))
    {
        // Bare numeric strings are interpreted as KiB for user-friendliness.
        multiplier = kKiB;
    }
    else if (EqualsIgnoreAsciiCase(unit, "mb"))
    {
        multiplier = kMiB;
    }
    else if (EqualsIgnoreAsciiCase(unit, "gb"))
    {
        multiplier = kGiB;
    }
    else
    {
        return false;
    }

    outBytes = MultiplyOrSaturate(number, multiplier);
    return true;
}

bool GetDirectoryCacheBytes(yyjson_val* obj, const char* key, uint64_t& outBytes) noexcept
{
    yyjson_val* v = yyjson_obj_get(obj, key);
    if (! v)
    {
        return false;
    }

    constexpr uint64_t kKiB = 1024ull;

    if (yyjson_is_uint(v))
    {
        const uint64_t kiloBytes = yyjson_get_uint(v);
        outBytes                 = MultiplyOrSaturate(kiloBytes, kKiB);
        return true;
    }

    if (yyjson_is_sint(v))
    {
        const int64_t kiloBytesSigned = yyjson_get_sint(v);
        if (kiloBytesSigned < 0)
        {
            return false;
        }
        outBytes = MultiplyOrSaturate(static_cast<uint64_t>(kiloBytesSigned), kKiB);
        return true;
    }

    if (yyjson_is_str(v))
    {
        const char* s = yyjson_get_str(v);
        if (! s)
        {
            return false;
        }

        uint64_t parsed = 0;
        if (! TryParseByteSizeText(std::string_view(s), parsed))
        {
            return false;
        }

        outBytes = parsed;
        return true;
    }

    return false;
}

bool GetDouble(yyjson_val* obj, const char* key, double& out) noexcept
{
    yyjson_val* v = yyjson_obj_get(obj, key);
    if (! v)
    {
        return false;
    }

    if (yyjson_is_real(v))
    {
        out = yyjson_get_real(v);
        return true;
    }
    if (yyjson_is_sint(v))
    {
        out = static_cast<double>(yyjson_get_sint(v));
        return true;
    }
    if (yyjson_is_uint(v))
    {
        out = static_cast<double>(yyjson_get_uint(v));
        return true;
    }

    return false;
}

yyjson_val* GetObj(yyjson_val* obj, const char* key) noexcept
{
    yyjson_val* v = yyjson_obj_get(obj, key);
    if (! v || ! yyjson_is_obj(v))
    {
        return nullptr;
    }
    return v;
}

yyjson_val* GetArr(yyjson_val* obj, const char* key) noexcept
{
    yyjson_val* v = yyjson_obj_get(obj, key);
    if (! v || ! yyjson_is_arr(v))
    {
        return nullptr;
    }
    return v;
}

std::optional<std::string_view> GetString(yyjson_val* obj, const char* key) noexcept
{
    yyjson_val* v = yyjson_obj_get(obj, key);
    if (! v || ! yyjson_is_str(v))
    {
        return std::nullopt;
    }
    const char* s = yyjson_get_str(v);
    if (! s)
    {
        return std::nullopt;
    }
    return std::string_view(s);
}

template <typename TNormalizeColumnId>
void ParseGridColumnLayout(yyjson_val* section,
                           const char* propertyName,
                           std::vector<Common::Settings::GridColumnLayoutEntry>& layout,
                           TNormalizeColumnId&& normalizeColumnId)
{
    yyjson_val* layoutArray = yyjson_obj_get(section, propertyName);
    if (! layoutArray || ! yyjson_is_arr(layoutArray))
    {
        return;
    }

    const size_t entryCount = yyjson_arr_size(layoutArray);
    layout.reserve(layout.size() + entryCount);
    for (size_t entryIndex = 0; entryIndex < entryCount; ++entryIndex)
    {
        yyjson_val* entry = yyjson_arr_get(layoutArray, entryIndex);
        if (! entry || ! yyjson_is_obj(entry))
        {
            continue;
        }

        const std::optional<std::string_view> columnId = GetString(entry, "columnId");
        if (! columnId.has_value())
        {
            continue;
        }

        Common::Settings::GridColumnLayoutEntry layoutEntry{};
        layoutEntry.columnId = normalizeColumnId(columnId.value());
        if (layoutEntry.columnId.empty())
        {
            continue;
        }

        if (yyjson_val* displayIndex = yyjson_obj_get(entry, "displayIndex"); displayIndex && yyjson_is_uint(displayIndex))
        {
            layoutEntry.displayIndex = static_cast<uint32_t>(yyjson_get_uint(displayIndex));
        }
        if (yyjson_val* widthDip = yyjson_obj_get(entry, "widthDip"); widthDip && yyjson_is_num(widthDip))
        {
            layoutEntry.widthDip = static_cast<float>(std::clamp(yyjson_get_num(widthDip), 0.0, 10000.0));
        }

        layout.push_back(std::move(layoutEntry));
    }
}

HRESULT ConvertYyjsonToJsonValue(yyjson_val* val, Common::Settings::JsonValue& out) noexcept
{
    if (! val || yyjson_is_null(val))
    {
        out.value = std::monostate{};
        return S_OK;
    }

    {
        if (yyjson_is_bool(val))
        {
            out.value = yyjson_get_bool(val) != 0;
            return S_OK;
        }

        if (yyjson_is_sint(val))
        {
            out.value = yyjson_get_sint(val);
            return S_OK;
        }

        if (yyjson_is_uint(val))
        {
            out.value = yyjson_get_uint(val);
            return S_OK;
        }

        if (yyjson_is_real(val))
        {
            out.value = yyjson_get_real(val);
            return S_OK;
        }

        if (yyjson_is_str(val))
        {
            const char* s = yyjson_get_str(val);
            if (! s)
            {
                out.value = std::string{};
                return S_OK;
            }
            out.value = std::string(s, yyjson_get_len(val));
            return S_OK;
        }

        if (yyjson_is_arr(val))
        {
            auto arr = std::make_shared<Common::Settings::JsonArray>();

            const size_t count = yyjson_arr_size(val);
            arr->items.reserve(count);

            for (size_t i = 0; i < count; ++i)
            {
                yyjson_val* item = yyjson_arr_get(val, i);
                Common::Settings::JsonValue converted;
                const HRESULT hr = ConvertYyjsonToJsonValue(item, converted);
                if (FAILED(hr))
                {
                    return hr;
                }
                arr->items.push_back(std::move(converted));
            }

            out.value = std::move(arr);
            return S_OK;
        }

        if (yyjson_is_obj(val))
        {
            auto obj = std::make_shared<Common::Settings::JsonObject>();

            const size_t count = yyjson_obj_size(val);
            obj->members.reserve(count);

            yyjson_val* key      = nullptr;
            yyjson_obj_iter iter = yyjson_obj_iter_with(val);
            while ((key = yyjson_obj_iter_next(&iter)))
            {
                yyjson_val* memberVal = yyjson_obj_iter_get_val(key);
                if (! key || ! yyjson_is_str(key) || ! memberVal)
                {
                    continue;
                }

                const char* keyStr = yyjson_get_str(key);
                if (! keyStr)
                {
                    continue;
                }
                std::string keyText(keyStr, yyjson_get_len(key));

                Common::Settings::JsonValue converted;
                const HRESULT hr = ConvertYyjsonToJsonValue(memberVal, converted);
                if (FAILED(hr))
                {
                    return hr;
                }

                obj->members.emplace_back(std::move(keyText), std::move(converted));
            }

            out.value = std::move(obj);
            return S_OK;
        }

        out.value = std::monostate{};
        return S_OK;
    }
}

yyjson_mut_val* NewYyjsonFromJsonValue(yyjson_mut_doc* doc, const Common::Settings::JsonValue& value, HRESULT& outHr) noexcept
{
    outHr = S_OK;

    if (! doc)
    {
        outHr = E_POINTER;
        return nullptr;
    }

    {
        if (std::holds_alternative<std::monostate>(value.value))
        {
            yyjson_mut_val* v = yyjson_mut_null(doc);
            if (! v)
            {
                outHr = E_OUTOFMEMORY;
            }
            return v;
        }

        if (const bool* b = std::get_if<bool>(&value.value))
        {
            yyjson_mut_val* v = yyjson_mut_bool(doc, *b ? 1 : 0);
            if (! v)
            {
                outHr = E_OUTOFMEMORY;
            }
            return v;
        }

        if (const int64_t* i = std::get_if<int64_t>(&value.value))
        {
            yyjson_mut_val* v = yyjson_mut_sint(doc, *i);
            if (! v)
            {
                outHr = E_OUTOFMEMORY;
            }
            return v;
        }

        if (const uint64_t* u = std::get_if<uint64_t>(&value.value))
        {
            yyjson_mut_val* v = yyjson_mut_uint(doc, *u);
            if (! v)
            {
                outHr = E_OUTOFMEMORY;
            }
            return v;
        }

        if (const double* d = std::get_if<double>(&value.value))
        {
            yyjson_mut_val* v = yyjson_mut_real(doc, *d);
            if (! v)
            {
                outHr = E_OUTOFMEMORY;
            }
            return v;
        }

        if (const std::string* s = std::get_if<std::string>(&value.value))
        {
            yyjson_mut_val* v = yyjson_mut_strncpy(doc, s->c_str(), s->size());
            if (! v)
            {
                outHr = E_OUTOFMEMORY;
            }
            return v;
        }

        if (const Common::Settings::JsonValue::ArrayPtr* arrPtr = std::get_if<Common::Settings::JsonValue::ArrayPtr>(&value.value))
        {
            yyjson_mut_val* arr = yyjson_mut_arr(doc);
            if (! arr)
            {
                outHr = E_OUTOFMEMORY;
                return nullptr;
            }

            if (*arrPtr)
            {
                for (const auto& item : (*arrPtr)->items)
                {
                    HRESULT itemHr        = S_OK;
                    yyjson_mut_val* entry = NewYyjsonFromJsonValue(doc, item, itemHr);
                    if (! entry)
                    {
                        outHr = itemHr;
                        return nullptr;
                    }
                    yyjson_mut_arr_add_val(arr, entry);
                }
            }

            return arr;
        }

        if (const Common::Settings::JsonValue::ObjectPtr* objPtr = std::get_if<Common::Settings::JsonValue::ObjectPtr>(&value.value))
        {
            yyjson_mut_val* obj = yyjson_mut_obj(doc);
            if (! obj)
            {
                outHr = E_OUTOFMEMORY;
                return nullptr;
            }

            if (*objPtr)
            {
                for (const auto& [k, v] : (*objPtr)->members)
                {
                    yyjson_mut_val* key = yyjson_mut_strncpy(doc, k.c_str(), k.size());
                    if (! key)
                    {
                        outHr = E_OUTOFMEMORY;
                        return nullptr;
                    }

                    HRESULT valHr       = S_OK;
                    yyjson_mut_val* val = NewYyjsonFromJsonValue(doc, v, valHr);
                    if (! val)
                    {
                        outHr = valHr;
                        return nullptr;
                    }

                    yyjson_mut_obj_add(obj, key, val);
                }
            }

            return obj;
        }

        outHr = E_UNEXPECTED;
        return nullptr;
    }
}

[[nodiscard]] bool TryParseWindowPlacement(yyjson_val* value, Common::Settings::WindowPlacement& placement, bool strictOptionalFields) noexcept
{
    if (value == nullptr || ! yyjson_is_obj(value))
    {
        return false;
    }

    const auto stateText = GetString(value, "state");
    if (! stateText.has_value() || (stateText.value() != "normal" && stateText.value() != "maximized"))
    {
        return false;
    }
    placement.state = stateText.value() == "maximized" ? Common::Settings::WindowState::Maximized : Common::Settings::WindowState::Normal;

    yyjson_val* bounds = GetObj(value, "bounds");
    if (bounds == nullptr)
    {
        return false;
    }
    yyjson_val* vx = yyjson_obj_get(bounds, "x");
    yyjson_val* vy = yyjson_obj_get(bounds, "y");
    yyjson_val* vw = yyjson_obj_get(bounds, "width");
    yyjson_val* vh = yyjson_obj_get(bounds, "height");
    if (! vx || ! vy || ! vw || ! vh || ! yyjson_is_int(vx) || ! yyjson_is_int(vy) || ! yyjson_is_int(vw) || ! yyjson_is_int(vh))
    {
        return false;
    }
    const auto getInt64 = [](yyjson_val* number) noexcept -> std::optional<int64_t>
    {
        if (yyjson_is_sint(number))
        {
            return yyjson_get_sint(number);
        }
        const uint64_t value = yyjson_get_uint(number);
        return value <= static_cast<uint64_t>((std::numeric_limits<int64_t>::max)()) ? std::optional<int64_t>{static_cast<int64_t>(value)} : std::nullopt;
    };
    const auto xValue      = getInt64(vx);
    const auto yValue      = getInt64(vy);
    const auto widthValue  = getInt64(vw);
    const auto heightValue = getInt64(vh);
    if (! xValue.has_value() || ! yValue.has_value() || ! widthValue.has_value() || ! heightValue.has_value())
    {
        return false;
    }
    const int64_t x      = xValue.value();
    const int64_t y      = yValue.value();
    const int64_t width  = widthValue.value();
    const int64_t height = heightValue.value();
    if (x < (std::numeric_limits<int>::min)() || x > (std::numeric_limits<int>::max)() || y < (std::numeric_limits<int>::min)() ||
        y > (std::numeric_limits<int>::max)() || width <= 0 || width > (std::numeric_limits<int>::max)() || height <= 0 ||
        height > (std::numeric_limits<int>::max)())
    {
        return false;
    }
    placement.bounds = {.x = static_cast<int>(x), .y = static_cast<int>(y), .width = static_cast<int>(width), .height = static_cast<int>(height)};

    if (yyjson_val* dpi = yyjson_obj_get(value, "dpi"); dpi != nullptr)
    {
        if (! yyjson_is_uint(dpi) || yyjson_get_uint(dpi) == 0u || yyjson_get_uint(dpi) > (std::numeric_limits<uint32_t>::max)())
        {
            if (strictOptionalFields)
            {
                return false;
            }
        }
        else
        {
            placement.dpi = static_cast<uint32_t>(yyjson_get_uint(dpi));
        }
    }
    if (yyjson_val* monitor = yyjson_obj_get(value, "monitorDeviceName"); monitor != nullptr)
    {
        const auto monitorText = GetString(value, "monitorDeviceName");
        if (! monitorText.has_value() || monitorText->empty() || monitorText->size() > 128u)
        {
            return ! strictOptionalFields;
        }
        placement.monitorDeviceName = Utf16FromUtf8(monitorText.value());
        if (placement.monitorDeviceName.empty())
        {
            return ! strictOptionalFields;
        }
    }
    return true;
}

void ParseWindows(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* windows = yyjson_obj_get(root, "windows");
    if (! windows || ! yyjson_is_obj(windows))
    {
        return;
    }

    yyjson_val* key      = nullptr;
    yyjson_val* val      = nullptr;
    yyjson_obj_iter iter = yyjson_obj_iter_with(windows);
    while ((key = yyjson_obj_iter_next(&iter)))
    {
        val = yyjson_obj_iter_get_val(key);
        if (! val || ! yyjson_is_obj(val) || ! yyjson_is_str(key))
        {
            continue;
        }

        const char* keyStr = yyjson_get_str(key);
        if (! keyStr)
        {
            continue;
        }

        Common::Settings::WindowPlacement placement;
        if (! TryParseWindowPlacement(val, placement, false))
        {
            continue;
        }

        const std::wstring id = Utf16FromUtf8(keyStr);
        if (! id.empty())
        {
            out.windows[id] = std::move(placement);
        }
    }
}

void ParseTheme(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* theme = yyjson_obj_get(root, "theme");
    if (! theme || ! yyjson_is_obj(theme))
    {
        return;
    }

    const auto currentId = GetString(theme, "currentThemeId");
    if (currentId)
    {
        const std::wstring currentWide = Utf16FromUtf8(*currentId);
        if (! currentWide.empty())
        {
            out.theme.currentThemeId = currentWide;
        }
    }

    yyjson_val* themes = GetArr(theme, "themes");
    if (! themes)
    {
        return;
    }

    const size_t count = yyjson_arr_size(themes);
    out.theme.themes.clear();
    out.theme.opaqueThemeEntries.clear();
    out.theme.themes.reserve(count);
    out.theme.opaqueThemeEntries.reserve(count);
    uint32_t unusableThemeEntryCount = 0u;
    uint32_t skippedColorEntryCount  = 0u;
    uint32_t duplicateThemeIdCount   = 0u;

    for (size_t i = 0; i < count; ++i)
    {
        yyjson_val* item = yyjson_arr_get(themes, i);
        if (! item)
        {
            continue;
        }

        Common::Settings::JsonValue itemJson;
        if (FAILED(ConvertYyjsonToJsonValue(item, itemJson)))
        {
            ++unusableThemeEntryCount;
            continue;
        }

        Common::Settings::ThemeDefinition def;
        uint32_t skippedColorEntries = 0u;
        if (FAILED(Common::Settings::ParseThemeDefinitionFromValue(
                itemJson, def, Common::Settings::ThemeDefinitionParseMode::LenientInline, nullptr, nullptr, &skippedColorEntries)))
        {
            ++unusableThemeEntryCount;
            out.theme.opaqueThemeEntries.push_back({.originalIndex = i, .value = std::move(itemJson)});
            continue;
        }
        skippedColorEntryCount += skippedColorEntries;

        const auto duplicate = std::find_if(out.theme.themes.begin(), out.theme.themes.end(), [&](const Common::Settings::ThemeDefinition& existing) noexcept {
            return existing.id == def.id;
        });
        if (duplicate != out.theme.themes.end())
        {
            ++duplicateThemeIdCount;
            out.theme.opaqueThemeEntries.push_back({.originalIndex = i, .value = std::move(itemJson)});
            continue;
        }

        out.theme.themes.push_back(std::move(def));
    }

    if (unusableThemeEntryCount != 0u || skippedColorEntryCount != 0u || duplicateThemeIdCount != 0u)
    {
        Debug::Warning(L"Inline settings themes recovered with unusableEntries={}, skippedColorEntries={}, duplicateIds={}.",
                       unusableThemeEntryCount,
                       skippedColorEntryCount,
                       duplicateThemeIdCount);
    }
}

void ParsePlugins(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* plugins = yyjson_obj_get(root, "plugins");
    if (! plugins || ! yyjson_is_obj(plugins))
    {
        return;
    }

    const auto currentId = GetString(plugins, "currentFileSystemPluginId");
    if (currentId)
    {
        const std::wstring currentWide = Utf16FromUtf8(*currentId);
        if (! currentWide.empty())
        {
            out.plugins.currentFileSystemPluginId = currentWide;
        }
    }

    yyjson_val* disabled = GetArr(plugins, "disabledPluginIds");
    if (disabled)
    {
        out.plugins.disabledPluginIds.clear();

        const size_t count = yyjson_arr_size(disabled);
        out.plugins.disabledPluginIds.reserve(count);

        for (size_t i = 0; i < count; ++i)
        {
            yyjson_val* v = yyjson_arr_get(disabled, i);
            if (! v || ! yyjson_is_str(v))
            {
                continue;
            }
            const char* s = yyjson_get_str(v);
            if (! s)
            {
                continue;
            }
            std::wstring id = Utf16FromUtf8(s);
            if (id.empty())
            {
                continue;
            }
            out.plugins.disabledPluginIds.push_back(std::move(id));
        }
    }

    yyjson_val* custom = GetArr(plugins, "customPluginPaths");
    if (custom)
    {
        out.plugins.customPluginPaths.clear();

        const size_t count = yyjson_arr_size(custom);
        out.plugins.customPluginPaths.reserve(count);

        for (size_t i = 0; i < count; ++i)
        {
            yyjson_val* v = yyjson_arr_get(custom, i);
            if (! v || ! yyjson_is_str(v))
            {
                continue;
            }
            const char* s = yyjson_get_str(v);
            if (! s)
            {
                continue;
            }
            std::wstring pathText = Utf16FromUtf8(s);
            if (pathText.empty())
            {
                continue;
            }
            out.plugins.customPluginPaths.emplace_back(std::filesystem::path(std::move(pathText)));
        }
    }

    yyjson_val* configs = GetObj(plugins, "configurationByPluginId");
    if (configs)
    {
        out.plugins.configurationByPluginId.clear();

        yyjson_val* key      = nullptr;
        yyjson_val* val      = nullptr;
        yyjson_obj_iter iter = yyjson_obj_iter_with(configs);
        while ((key = yyjson_obj_iter_next(&iter)))
        {
            val = yyjson_obj_iter_get_val(key);
            if (! key || ! yyjson_is_str(key) || ! val)
            {
                continue;
            }

            const char* keyStr = yyjson_get_str(key);
            if (! keyStr)
            {
                continue;
            }

            std::wstring id = Utf16FromUtf8(keyStr);
            if (id.empty())
            {
                continue;
            }

            Common::Settings::JsonValue config;
            if (yyjson_is_str(val))
            {
                const char* valStr = yyjson_get_str(val);
                if (! valStr)
                {
                    continue;
                }

                std::string configText(valStr, yyjson_get_len(val));

                yyjson_read_err configErr{};
                yyjson_doc* configDoc = yyjson_read_opts(configText.data(), configText.size(), YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM, nullptr, &configErr);
                if (! configDoc)
                {
                    continue;
                }

                auto freeConfigDoc = wil::scope_exit([&] { yyjson_doc_free(configDoc); });

                yyjson_val* configRoot = yyjson_doc_get_root(configDoc);
                if (! configRoot)
                {
                    continue;
                }

                const HRESULT cfgHr = ConvertYyjsonToJsonValue(configRoot, config);
                if (FAILED(cfgHr))
                {
                    continue;
                }
            }
            else
            {
                const HRESULT cfgHr = ConvertYyjsonToJsonValue(val, config);
                if (FAILED(cfgHr))
                {
                    continue;
                }
            }

            out.plugins.configurationByPluginId.emplace(std::move(id), std::move(config));
        }
    }

    const auto migratePluginId = [](std::wstring& id)
    {
        if (id == L"builtin/filesystem" || id == L"file")
        {
            id = L"builtin/file-system";
            return;
        }

        if (id == L"optional/filesystemDummy" || id == L"fk")
        {
            id = L"builtin/file-system-dummy";
        }
    };

    migratePluginId(out.plugins.currentFileSystemPluginId);

    for (auto& id : out.plugins.disabledPluginIds)
    {
        migratePluginId(id);
    }

    if (! out.plugins.configurationByPluginId.empty())
    {
        std::unordered_map<std::wstring, Common::Settings::JsonValue> migrated;
        migrated.reserve(out.plugins.configurationByPluginId.size());

        for (auto& [id, config] : out.plugins.configurationByPluginId)
        {
            std::wstring newId = id;
            migratePluginId(newId);
            migrated.emplace(std::move(newId), std::move(config));
        }

        out.plugins.configurationByPluginId = std::move(migrated);
    }
}

void ParseExtensions(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* extensions = yyjson_obj_get(root, "extensions");
    if (! extensions || ! yyjson_is_obj(extensions))
    {
        return;
    }

    auto parseExtMap = [&](const char* field, std::unordered_map<std::wstring, std::wstring>& target)
    {
        yyjson_val* openWith = yyjson_obj_get(extensions, field);
        if (! openWith || ! yyjson_is_obj(openWith))
        {
            return;
        }

        target.clear();

        yyjson_val* key      = nullptr;
        yyjson_val* val      = nullptr;
        yyjson_obj_iter iter = yyjson_obj_iter_with(openWith);
        while ((key = yyjson_obj_iter_next(&iter)))
        {
            val = yyjson_obj_iter_get_val(key);
            if (! key || ! yyjson_is_str(key) || ! val || ! yyjson_is_str(val))
            {
                continue;
            }

            const char* keyStr = yyjson_get_str(key);
            if (! keyStr)
            {
                continue;
            }

            const char* valStr = yyjson_get_str(val);
            if (! valStr)
            {
                continue;
            }

            std::wstring ext = Utf16FromUtf8(keyStr);
            if (ext.empty())
            {
                continue;
            }

            if (ext.front() != L'.')
            {
                ext.insert(ext.begin(), L'.');
            }

            std::transform(ext.begin(), ext.end(), ext.begin(), [](wchar_t ch) { return static_cast<wchar_t>(std::towlower(static_cast<wint_t>(ch))); });

            std::wstring pluginId = Utf16FromUtf8(valStr);
            target[ext]           = std::move(pluginId);
        }
    };

    parseExtMap("openWithFileSystemByExtension", out.extensions.openWithFileSystemByExtension);
}

[[nodiscard]] HRESULT InvalidFileActionSettings(std::wstring_view reason) noexcept
{
    Debug::Error(L"Invalid Settings Store file-action data: {}", reason);
    return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
}

[[nodiscard]] std::optional<std::string_view> TryReadOptionalString(yyjson_val* obj, const char* key, HRESULT& outHr) noexcept
{
    yyjson_val* value = yyjson_obj_get(obj, key);
    if (! value)
    {
        return std::nullopt;
    }

    if (! yyjson_is_str(value))
    {
        outHr = InvalidFileActionSettings(std::format(L"expected string value for '{}'", Utf16FromUtf8(key)));
        return std::nullopt;
    }

    const char* text = yyjson_get_str(value);
    if (! text)
    {
        outHr = InvalidFileActionSettings(std::format(L"expected string value for '{}'", Utf16FromUtf8(key)));
        return std::nullopt;
    }

    return std::string_view(text, yyjson_get_len(value));
}

[[nodiscard]] HRESULT ReadOptionalWideString(yyjson_val* obj, const char* key, std::wstring& out, bool* wasPresent = nullptr) noexcept
{
    out.clear();
    if (wasPresent != nullptr)
    {
        *wasPresent = false;
    }

    HRESULT hr                                 = S_OK;
    const std::optional<std::string_view> text = TryReadOptionalString(obj, key, hr);
    if (FAILED(hr))
    {
        return hr;
    }
    if (! text.has_value())
    {
        return S_OK;
    }

    out = Utf16FromUtf8(text.value());
    if (wasPresent != nullptr)
    {
        *wasPresent = true;
    }
    return S_OK;
}

[[nodiscard]] HRESULT ReadRequiredWideString(yyjson_val* obj, const char* key, std::wstring& out) noexcept
{
    bool wasPresent = false;
    if (const HRESULT hr = ReadOptionalWideString(obj, key, out, &wasPresent); FAILED(hr))
    {
        return hr;
    }
    if (! wasPresent)
    {
        return InvalidFileActionSettings(std::format(L"missing required string '{}'", Utf16FromUtf8(key)));
    }
    return S_OK;
}

[[nodiscard]] HRESULT ReadRequiredUtf8String(yyjson_val* obj, const char* key, std::string_view& out) noexcept
{
    HRESULT hr                                 = S_OK;
    const std::optional<std::string_view> text = TryReadOptionalString(obj, key, hr);
    if (FAILED(hr))
    {
        return hr;
    }
    if (! text.has_value())
    {
        return InvalidFileActionSettings(std::format(L"missing required string '{}'", Utf16FromUtf8(key)));
    }
    out = text.value();
    return S_OK;
}

[[nodiscard]] bool IsAsciiAlnum(wchar_t ch) noexcept
{
    return (ch >= L'0' && ch <= L'9') || (ch >= L'A' && ch <= L'Z') || (ch >= L'a' && ch <= L'z');
}

[[nodiscard]] bool IsValidFileActionId(std::wstring_view id) noexcept
{
    if (id.empty() || id.size() > 64u || ! IsAsciiAlnum(id.front()))
    {
        return false;
    }

    for (const wchar_t ch : id)
    {
        if (! IsAsciiAlnum(ch) && ch != L'_' && ch != L'.' && ch != L'-' && ch != L'/')
        {
            return false;
        }
    }
    return true;
}

[[nodiscard]] bool IsValidFileActionExtension(std::wstring_view extension) noexcept
{
    if (extension.size() < 2u || extension.size() > 33u || extension.front() != L'.' || ! IsAsciiAlnum(extension[1]))
    {
        return false;
    }

    for (size_t index = 2u; index < extension.size(); ++index)
    {
        const wchar_t ch = extension[index];
        if (! IsAsciiAlnum(ch) && ch != L'_' && ch != L'.' && ch != L'-')
        {
            return false;
        }
    }
    return true;
}

[[nodiscard]] std::optional<Common::Settings::FileActionKind> ParseFileActionKind(std::string_view kind) noexcept
{
    if (kind == "viewerPlugin")
    {
        return Common::Settings::FileActionKind::ViewerPlugin;
    }
    if (kind == "externalProgram")
    {
        return Common::Settings::FileActionKind::ExternalProgram;
    }
    return std::nullopt;
}

[[nodiscard]] const char* FileActionKindToString(Common::Settings::FileActionKind kind) noexcept
{
    switch (kind)
    {
        case Common::Settings::FileActionKind::ViewerPlugin: return "viewerPlugin";
        case Common::Settings::FileActionKind::ExternalProgram: return "externalProgram";
    }
    return "externalProgram";
}

[[nodiscard]] std::optional<Common::Settings::FileActionMatchKind> ParseFileActionMatchKind(std::string_view kind) noexcept
{
    if (kind == "default")
    {
        return Common::Settings::FileActionMatchKind::Default;
    }
    if (kind == "extension")
    {
        return Common::Settings::FileActionMatchKind::Extension;
    }
    if (kind == "pattern")
    {
        return Common::Settings::FileActionMatchKind::Pattern;
    }
    return std::nullopt;
}

[[nodiscard]] const char* FileActionMatchKindToString(Common::Settings::FileActionMatchKind kind) noexcept
{
    switch (kind)
    {
        case Common::Settings::FileActionMatchKind::Default: return "default";
        case Common::Settings::FileActionMatchKind::Extension: return "extension";
        case Common::Settings::FileActionMatchKind::Pattern: return "pattern";
    }
    return "default";
}

[[nodiscard]] HRESULT ParseStringArray(yyjson_val* obj, const char* key, std::vector<std::wstring>& out) noexcept
{
    yyjson_val* arr = yyjson_obj_get(obj, key);
    if (! arr)
    {
        return S_OK;
    }
    if (! yyjson_is_arr(arr))
    {
        return InvalidFileActionSettings(std::format(L"expected array value for '{}'", Utf16FromUtf8(key)));
    }

    out.clear();
    out.reserve(yyjson_arr_size(arr));

    std::unordered_set<std::wstring> seen;
    size_t index     = 0;
    size_t max       = 0;
    yyjson_val* item = nullptr;
    yyjson_arr_foreach(arr, index, max, item)
    {
        if (! item || ! yyjson_is_str(item))
        {
            return InvalidFileActionSettings(std::format(L"expected string item in '{}'", Utf16FromUtf8(key)));
        }
        const char* text = yyjson_get_str(item);
        if (! text)
        {
            return InvalidFileActionSettings(std::format(L"expected string item in '{}'", Utf16FromUtf8(key)));
        }
        std::wstring wide = Utf16FromUtf8(std::string_view(text, yyjson_get_len(item)));
        if (wide.empty())
        {
            return InvalidFileActionSettings(std::format(L"empty string item in '{}'", Utf16FromUtf8(key)));
        }
        if (! seen.insert(wide).second)
        {
            return InvalidFileActionSettings(std::format(L"duplicate string item in '{}'", Utf16FromUtf8(key)));
        }
        out.push_back(std::move(wide));
    }

    return S_OK;
}

[[nodiscard]] HRESULT ParseFileActionMatch(yyjson_val* item, Common::Settings::FileActionMatch& match) noexcept
{
    match = Common::Settings::FileActionMatch{};
    if (! item || ! yyjson_is_obj(item))
    {
        return InvalidFileActionSettings(L"expected object file-action match");
    }

    std::string_view kindText;
    if (const HRESULT hr = ReadRequiredUtf8String(item, "kind", kindText); FAILED(hr))
    {
        return hr;
    }
    const std::optional<Common::Settings::FileActionMatchKind> kind = ParseFileActionMatchKind(kindText);
    if (! kind.has_value())
    {
        return InvalidFileActionSettings(std::format(L"unknown file-action match kind '{}'", Utf16FromUtf8(kindText)));
    }
    match.kind = kind.value();

    if (const HRESULT hr = ReadOptionalWideString(item, "value", match.value); FAILED(hr))
    {
        return hr;
    }

    switch (match.kind)
    {
        case Common::Settings::FileActionMatchKind::Default:
            if (! match.value.empty())
            {
                return InvalidFileActionSettings(L"default file-action matches must not specify a value");
            }
            break;
        case Common::Settings::FileActionMatchKind::Extension:
            if (! IsValidFileActionExtension(match.value))
            {
                return InvalidFileActionSettings(std::format(L"invalid file-action extension '{}'", match.value));
            }
            break;
        case Common::Settings::FileActionMatchKind::Pattern:
            if (match.value.empty())
            {
                return InvalidFileActionSettings(L"pattern file-action matches must specify a value");
            }
            if (match.value.size() > 512u)
            {
                return InvalidFileActionSettings(L"pattern file-action matches must not exceed 512 characters");
            }
            break;
    }

    return S_OK;
}

[[nodiscard]] HRESULT ParseFileActionMatches(yyjson_val* obj, const char* key, std::vector<Common::Settings::FileActionMatch>& out) noexcept
{
    yyjson_val* arr = yyjson_obj_get(obj, key);
    if (! arr)
    {
        return S_OK;
    }
    if (! yyjson_is_arr(arr))
    {
        return InvalidFileActionSettings(std::format(L"expected array value for '{}'", Utf16FromUtf8(key)));
    }

    out.clear();
    out.reserve(yyjson_arr_size(arr));
    size_t index     = 0;
    size_t max       = 0;
    yyjson_val* item = nullptr;
    yyjson_arr_foreach(arr, index, max, item)
    {
        Common::Settings::FileActionMatch match{};
        if (const HRESULT hr = ParseFileActionMatch(item, match); FAILED(hr))
        {
            return hr;
        }
        out.push_back(std::move(match));
    }

    return S_OK;
}

[[nodiscard]] HRESULT ParseFileActionApplicability(yyjson_val* item, Common::Settings::FileActionDefinition& action) noexcept
{
    yyjson_val* appliesTo = yyjson_obj_get(item, "appliesTo");
    if (! appliesTo)
    {
        return S_OK;
    }
    if (! yyjson_is_obj(appliesTo))
    {
        return InvalidFileActionSettings(L"expected object value for file-action appliesTo");
    }

    if (const HRESULT hr = ParseFileActionMatches(appliesTo, "matches", action.appliesTo.matches); FAILED(hr))
    {
        return hr;
    }
    return ParseStringArray(appliesTo, "computerNames", action.appliesTo.computerNames);
}

[[nodiscard]] HRESULT ValidateFileActionDefinition(Common::Settings::FileActionDefinition& action, bool pluginIdPresent, bool executablePathPresent) noexcept
{
    if (! IsValidFileActionId(action.id))
    {
        return InvalidFileActionSettings(std::format(L"invalid file-action id '{}'", action.id));
    }

    switch (action.kind)
    {
        case Common::Settings::FileActionKind::ViewerPlugin:
            if (! pluginIdPresent || action.pluginId.empty())
            {
                return InvalidFileActionSettings(std::format(L"viewerPlugin file action '{}' is missing pluginId", action.id));
            }
            if (executablePathPresent)
            {
                return InvalidFileActionSettings(std::format(L"viewerPlugin file action '{}' must not specify executablePath", action.id));
            }
            break;
        case Common::Settings::FileActionKind::ExternalProgram:
            if (! executablePathPresent || action.executablePath.empty())
            {
                return InvalidFileActionSettings(std::format(L"externalProgram file action '{}' is missing executablePath", action.id));
            }
            if (pluginIdPresent)
            {
                return InvalidFileActionSettings(std::format(L"externalProgram file action '{}' must not specify pluginId", action.id));
            }
            if (! Common::Paths::IsExplicitAbsoluteExecutablePath(action.executablePath))
            {
                // Preserve legacy relative actions for repair in Preferences, but never leave them launchable.
                action.enabled = false;
            }
            break;
    }

    return S_OK;
}

[[nodiscard]] HRESULT ParseFileActionDefinitions(yyjson_val* section, std::vector<Common::Settings::FileActionDefinition>& out) noexcept
{
    yyjson_val* actions = yyjson_obj_get(section, "actions");
    if (! actions)
    {
        return S_OK;
    }
    if (! yyjson_is_arr(actions))
    {
        return InvalidFileActionSettings(L"expected array value for file-action actions");
    }

    out.clear();
    out.reserve(yyjson_arr_size(actions));
    std::unordered_set<std::wstring> actionIds;

    size_t index     = 0;
    size_t max       = 0;
    yyjson_val* item = nullptr;
    yyjson_arr_foreach(actions, index, max, item)
    {
        if (! item || ! yyjson_is_obj(item))
        {
            return InvalidFileActionSettings(L"expected object item in file-action actions");
        }

        Common::Settings::FileActionDefinition action{};
        if (const HRESULT hr = ReadRequiredWideString(item, "id", action.id); FAILED(hr))
        {
            return hr;
        }
        if (! IsValidFileActionId(action.id))
        {
            return InvalidFileActionSettings(std::format(L"invalid file-action id '{}'", action.id));
        }
        if (! actionIds.insert(NormalizeFileActionIdKey(action.id)).second)
        {
            return InvalidFileActionSettings(std::format(L"duplicate file-action id '{}'", action.id));
        }

        bool displayNamePresent = false;
        if (const HRESULT hr = ReadOptionalWideString(item, "displayName", action.displayName, &displayNamePresent); FAILED(hr))
        {
            return hr;
        }
        if (displayNamePresent && action.displayName.empty())
        {
            return InvalidFileActionSettings(std::format(L"file action '{}' has an empty displayName", action.id));
        }

        std::string_view kindText;
        if (const HRESULT hr = ReadRequiredUtf8String(item, "kind", kindText); FAILED(hr))
        {
            return hr;
        }
        const std::optional<Common::Settings::FileActionKind> kind = ParseFileActionKind(kindText);
        if (! kind.has_value())
        {
            return InvalidFileActionSettings(std::format(L"unknown file-action kind '{}'", Utf16FromUtf8(kindText)));
        }
        action.kind = kind.value();

        bool pluginIdPresent = false;
        if (const HRESULT hr = ReadOptionalWideString(item, "pluginId", action.pluginId, &pluginIdPresent); FAILED(hr))
        {
            return hr;
        }
        bool executablePathPresent = false;
        if (const HRESULT hr = ReadOptionalWideString(item, "executablePath", action.executablePath, &executablePathPresent); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ReadOptionalWideString(item, "arguments", action.arguments); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ReadOptionalWideString(item, "workingDirectory", action.workingDirectory); FAILED(hr))
        {
            return hr;
        }
        if (yyjson_obj_get(item, "enabled"))
        {
            if (! GetBool(item, "enabled", action.enabled))
            {
                return InvalidFileActionSettings(std::format(L"file action '{}' has invalid enabled value", action.id));
            }
        }
        if (const HRESULT hr = ParseFileActionApplicability(item, action); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ValidateFileActionDefinition(action, pluginIdPresent, executablePathPresent); FAILED(hr))
        {
            return hr;
        }

        out.push_back(std::move(action));
    }

    return S_OK;
}

template <typename Rule> [[nodiscard]] HRESULT ParseAssociationRuleBase(yyjson_val* item, Rule& rule) noexcept
{
    if (! item || ! yyjson_is_obj(item))
    {
        return InvalidFileActionSettings(L"expected object item in file-action associations");
    }

    yyjson_val* match = yyjson_obj_get(item, "match");
    if (! match)
    {
        return InvalidFileActionSettings(L"missing required file-action association match");
    }
    if (const HRESULT hr = ParseFileActionMatch(match, rule.match); FAILED(hr))
    {
        return hr;
    }
    if (const HRESULT hr = ReadOptionalWideString(item, "computerName", rule.computerName); FAILED(hr))
    {
        return hr;
    }
    if (rule.computerName.size() > 63u)
    {
        return InvalidFileActionSettings(L"file-action association computerName is too long");
    }
    return S_OK;
}

[[nodiscard]] std::unordered_set<std::wstring> MakeFileActionIdSet(const std::vector<Common::Settings::FileActionDefinition>& actions)
{
    std::unordered_set<std::wstring> ids;
    ids.reserve(actions.size());
    for (const Common::Settings::FileActionDefinition& action : actions)
    {
        ids.insert(NormalizeFileActionIdKey(action.id));
    }
    return ids;
}

[[nodiscard]] HRESULT ValidateActionReference(const std::unordered_set<std::wstring>& actionIds,
                                              const std::wstring& actionId,
                                              std::wstring_view fieldName,
                                              bool required) noexcept
{
    if (actionId.empty())
    {
        return required ? InvalidFileActionSettings(std::format(L"missing required file-action reference '{}'", fieldName)) : S_OK;
    }
    if (! IsValidFileActionId(actionId))
    {
        return InvalidFileActionSettings(std::format(L"invalid file-action reference '{}' in '{}'", actionId, fieldName));
    }
    if (actionIds.find(NormalizeFileActionIdKey(actionId)) == actionIds.end())
    {
        return InvalidFileActionSettings(std::format(L"file-action reference '{}' in '{}' does not match an action id", actionId, fieldName));
    }
    return S_OK;
}

[[nodiscard]] std::wstring MakeAssociationKey(const Common::Settings::FileActionMatch& match, const std::wstring& computerName)
{
    std::wstring key;
    key.push_back(static_cast<wchar_t>(L'0' + static_cast<int>(match.kind)));
    key.push_back(L'\x1f');
    key.append(match.value);
    key.push_back(L'\x1f');
    key.append(computerName);
    return key;
}

[[nodiscard]] HRESULT ParseViewerFileActions(yyjson_val* section, Common::Settings::ViewerFileActionsSettings& out) noexcept
{
    out = Common::Settings::ViewerFileActionsSettings{};
    if (const HRESULT hr = ParseFileActionDefinitions(section, out.actions); FAILED(hr))
    {
        return hr;
    }
    yyjson_val* associations = yyjson_obj_get(section, "associations");
    if (! associations)
    {
        return S_OK;
    }
    if (! yyjson_is_arr(associations))
    {
        return InvalidFileActionSettings(L"expected array value for viewer file-action associations");
    }

    const std::unordered_set<std::wstring> actionIds = MakeFileActionIdSet(out.actions);
    std::unordered_set<std::wstring> associationKeys;
    out.associations.reserve(yyjson_arr_size(associations));
    size_t index     = 0;
    size_t max       = 0;
    yyjson_val* item = nullptr;
    yyjson_arr_foreach(associations, index, max, item)
    {
        Common::Settings::ViewerAssociationRule rule{};
        if (const HRESULT hr = ParseAssociationRuleBase(item, rule); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ReadRequiredWideString(item, "viewActionId", rule.viewActionId); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ReadOptionalWideString(item, "alternateViewActionId", rule.alternateViewActionId); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ValidateActionReference(actionIds, rule.viewActionId, L"viewActionId", true); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ValidateActionReference(actionIds, rule.alternateViewActionId, L"alternateViewActionId", false); FAILED(hr))
        {
            return hr;
        }

        const std::wstring key = MakeAssociationKey(rule.match, rule.computerName);
        if (! associationKeys.insert(key).second)
        {
            return InvalidFileActionSettings(L"duplicate viewer file-action association match and computerName");
        }
        out.associations.push_back(std::move(rule));
    }

    return S_OK;
}

[[nodiscard]] HRESULT ParseEditorFileActions(yyjson_val* section, Common::Settings::EditorFileActionsSettings& out) noexcept
{
    out = Common::Settings::EditorFileActionsSettings{};
    if (const HRESULT hr = ParseFileActionDefinitions(section, out.actions); FAILED(hr))
    {
        return hr;
    }
    for (const Common::Settings::FileActionDefinition& action : out.actions)
    {
        if (action.kind != Common::Settings::FileActionKind::ExternalProgram)
        {
            return InvalidFileActionSettings(std::format(L"editor file action '{}' must be externalProgram", action.id));
        }
    }

    yyjson_val* associations = yyjson_obj_get(section, "associations");
    if (! associations)
    {
        return S_OK;
    }
    if (! yyjson_is_arr(associations))
    {
        return InvalidFileActionSettings(L"expected array value for editor file-action associations");
    }

    const std::unordered_set<std::wstring> actionIds = MakeFileActionIdSet(out.actions);
    std::unordered_set<std::wstring> associationKeys;
    out.associations.reserve(yyjson_arr_size(associations));
    size_t index     = 0;
    size_t max       = 0;
    yyjson_val* item = nullptr;
    yyjson_arr_foreach(associations, index, max, item)
    {
        Common::Settings::EditorAssociationRule rule{};
        if (const HRESULT hr = ParseAssociationRuleBase(item, rule); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ReadRequiredWideString(item, "editActionId", rule.editActionId); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ReadOptionalWideString(item, "alternateEditActionId", rule.alternateEditActionId); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ReadOptionalWideString(item, "editNewActionId", rule.editNewActionId); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ValidateActionReference(actionIds, rule.editActionId, L"editActionId", true); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ValidateActionReference(actionIds, rule.alternateEditActionId, L"alternateEditActionId", false); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = ValidateActionReference(actionIds, rule.editNewActionId, L"editNewActionId", false); FAILED(hr))
        {
            return hr;
        }

        const std::wstring key = MakeAssociationKey(rule.match, rule.computerName);
        if (! associationKeys.insert(key).second)
        {
            return InvalidFileActionSettings(L"duplicate editor file-action association match and computerName");
        }
        out.associations.push_back(std::move(rule));
    }

    return S_OK;
}

[[nodiscard]] HRESULT ParseFileActions(yyjson_val* root, Common::Settings::Settings& out) noexcept
{
    yyjson_val* fileActions = yyjson_obj_get(root, "fileActions");
    if (! fileActions)
    {
        return S_OK;
    }
    if (! yyjson_is_obj(fileActions))
    {
        return InvalidFileActionSettings(L"expected object value for fileActions");
    }

    if (yyjson_val* viewers = yyjson_obj_get(fileActions, "viewers"))
    {
        if (! yyjson_is_obj(viewers))
        {
            return InvalidFileActionSettings(L"expected object value for fileActions.viewers");
        }
        if (const HRESULT hr = ParseViewerFileActions(viewers, out.fileActions.viewers); FAILED(hr))
        {
            return hr;
        }
    }
    if (yyjson_val* editors = yyjson_obj_get(fileActions, "editors"))
    {
        if (! yyjson_is_obj(editors))
        {
            return InvalidFileActionSettings(L"expected object value for fileActions.editors");
        }
        if (const HRESULT hr = ParseEditorFileActions(editors, out.fileActions.editors); FAILED(hr))
        {
            return hr;
        }
    }

    return S_OK;
}

[[nodiscard]] HRESULT ParseUserMenuSettings(yyjson_val* root, Common::Settings::UserMenuSettings& out) noexcept
{
    yyjson_val* section = yyjson_obj_get(root, "userMenu");
    if (! section)
    {
        return S_OK;
    }
    if (! yyjson_is_obj(section))
    {
        return InvalidFileActionSettings(L"expected object value for userMenu");
    }

    out = Common::Settings::UserMenuSettings{};
    return ParseFileActionDefinitions(section, out.actions);
}

[[nodiscard]] Common::Settings::MakeFileListSourceMode ParseMakeFileListSourceMode(std::string_view mode) noexcept
{
    if (mode == "currentFolder")
    {
        return Common::Settings::MakeFileListSourceMode::CurrentFolder;
    }
    return Common::Settings::MakeFileListSourceMode::Selection;
}

[[nodiscard]] const char* MakeFileListSourceModeToString(Common::Settings::MakeFileListSourceMode mode) noexcept
{
    switch (mode)
    {
        case Common::Settings::MakeFileListSourceMode::CurrentFolder: return "currentFolder";
        case Common::Settings::MakeFileListSourceMode::Selection: return "selection";
    }
    return "selection";
}

[[nodiscard]] Common::Settings::MakeFileListFormat ParseMakeFileListFormat(std::string_view format) noexcept
{
    if (format == "csv")
    {
        return Common::Settings::MakeFileListFormat::Csv;
    }
    if (format == "json")
    {
        return Common::Settings::MakeFileListFormat::Json;
    }
    return Common::Settings::MakeFileListFormat::Text;
}

[[nodiscard]] const char* MakeFileListFormatToString(Common::Settings::MakeFileListFormat format) noexcept
{
    switch (format)
    {
        case Common::Settings::MakeFileListFormat::Csv: return "csv";
        case Common::Settings::MakeFileListFormat::Json: return "json";
        case Common::Settings::MakeFileListFormat::Text: return "text";
    }
    return "text";
}

[[nodiscard]] Common::Settings::MakeFileListOutputTarget ParseMakeFileListOutputTarget(std::string_view target) noexcept
{
    if (target == "file")
    {
        return Common::Settings::MakeFileListOutputTarget::File;
    }
    return Common::Settings::MakeFileListOutputTarget::Clipboard;
}

[[nodiscard]] const char* MakeFileListOutputTargetToString(Common::Settings::MakeFileListOutputTarget target) noexcept
{
    switch (target)
    {
        case Common::Settings::MakeFileListOutputTarget::File: return "file";
        case Common::Settings::MakeFileListOutputTarget::Clipboard: return "clipboard";
    }
    return "clipboard";
}

void ParseMakeFileListSettings(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* section = GetObj(root, "makeFileList");
    if (! section)
    {
        return;
    }

    Common::Settings::MakeFileListSettings settings{};
    if (const auto sourceMode = GetString(section, "sourceMode"); sourceMode.has_value())
    {
        settings.sourceMode = ParseMakeFileListSourceMode(sourceMode.value());
    }
    if (yyjson_obj_get(section, "recursive"))
    {
        GetBool(section, "recursive", settings.recursive);
    }
    if (const auto format = GetString(section, "format"); format.has_value())
    {
        settings.format = ParseMakeFileListFormat(format.value());
    }
    if (const auto outputTarget = GetString(section, "outputTarget"); outputTarget.has_value())
    {
        settings.outputTarget = ParseMakeFileListOutputTarget(outputTarget.value());
    }
    if (const auto textMacro = GetString(section, "textMacro"); textMacro.has_value())
    {
        settings.textMacro = Utf16FromUtf8(textMacro.value());
    }
    if (const auto outputFile = GetString(section, "outputFile"); outputFile.has_value())
    {
        settings.outputFile = std::filesystem::path(Utf16FromUtf8(outputFile.value()));
    }
    if (yyjson_obj_get(section, "includeName"))
    {
        GetBool(section, "includeName", settings.includeName);
    }
    if (yyjson_obj_get(section, "includeFullPath"))
    {
        GetBool(section, "includeFullPath", settings.includeFullPath);
    }
    if (yyjson_obj_get(section, "includeSize"))
    {
        GetBool(section, "includeSize", settings.includeSize);
    }
    if (yyjson_obj_get(section, "includeModified"))
    {
        GetBool(section, "includeModified", settings.includeModified);
    }
    if (yyjson_obj_get(section, "includeAttributes"))
    {
        GetBool(section, "includeAttributes", settings.includeAttributes);
    }
    if (yyjson_obj_get(section, "includeDirectories"))
    {
        GetBool(section, "includeDirectories", settings.includeDirectories);
    }

    out.makeFileList = std::move(settings);
}

void NormalizeHistory(std::vector<std::filesystem::path>& history, size_t maxItems)
{
    std::vector<std::filesystem::path> normalized;
    normalized.reserve(std::min(history.size(), maxItems));

    for (const auto& path : history)
    {
        if (path.empty())
        {
            continue;
        }
        const bool already = std::find(normalized.begin(), normalized.end(), path) != normalized.end();
        if (already)
        {
            continue;
        }
        normalized.push_back(path);
        if (normalized.size() >= maxItems)
        {
            break;
        }
    }

    history = std::move(normalized);
}

Common::Settings::FolderDisplayMode ParseFolderDisplayMode(std::string_view display) noexcept
{
    if (display == "detailed")
    {
        return Common::Settings::FolderDisplayMode::Detailed;
    }
    if (display == "extraDetailed")
    {
        return Common::Settings::FolderDisplayMode::ExtraDetailed;
    }
    if (display == "thumbnails")
    {
        return Common::Settings::FolderDisplayMode::Thumbnails;
    }
    return Common::Settings::FolderDisplayMode::Brief;
}

const char* FolderDisplayModeToString(Common::Settings::FolderDisplayMode display) noexcept
{
    switch (display)
    {
        case Common::Settings::FolderDisplayMode::Brief: return "brief";
        case Common::Settings::FolderDisplayMode::Detailed: return "detailed";
        case Common::Settings::FolderDisplayMode::ExtraDetailed: return "extraDetailed";
        case Common::Settings::FolderDisplayMode::Thumbnails: return "thumbnails";
    }
    return "brief";
}

Common::Settings::ConnectionAuthMode ParseConnectionAuthMode(std::string_view auth) noexcept
{
    if (auth == "anonymous")
    {
        return Common::Settings::ConnectionAuthMode::Anonymous;
    }
    if (auth == "sshKey")
    {
        return Common::Settings::ConnectionAuthMode::SshKey;
    }
    if (auth == "oauth2Pkce")
    {
        return Common::Settings::ConnectionAuthMode::OAuth2Pkce;
    }
    return Common::Settings::ConnectionAuthMode::Password;
}

const char* ConnectionAuthModeToString(Common::Settings::ConnectionAuthMode auth) noexcept
{
    switch (auth)
    {
        case Common::Settings::ConnectionAuthMode::Anonymous: return "anonymous";
        case Common::Settings::ConnectionAuthMode::Password: return "password";
        case Common::Settings::ConnectionAuthMode::SshKey: return "sshKey";
        case Common::Settings::ConnectionAuthMode::OAuth2Pkce: return "oauth2Pkce";
    }
    return "password";
}

Common::Settings::FolderSortBy ParseFolderSortBy(std::string_view sortBy) noexcept
{
    if (sortBy == "none")
    {
        return Common::Settings::FolderSortBy::None;
    }
    if (sortBy == "extension")
    {
        return Common::Settings::FolderSortBy::Extension;
    }
    if (sortBy == "time")
    {
        return Common::Settings::FolderSortBy::Time;
    }
    if (sortBy == "size")
    {
        return Common::Settings::FolderSortBy::Size;
    }
    if (sortBy == "attributes")
    {
        return Common::Settings::FolderSortBy::Attributes;
    }
    return Common::Settings::FolderSortBy::Name;
}

const char* FolderSortByToString(Common::Settings::FolderSortBy sortBy) noexcept
{
    switch (sortBy)
    {
        case Common::Settings::FolderSortBy::Name: return "name";
        case Common::Settings::FolderSortBy::Extension: return "extension";
        case Common::Settings::FolderSortBy::Time: return "time";
        case Common::Settings::FolderSortBy::Size: return "size";
        case Common::Settings::FolderSortBy::Attributes: return "attributes";
        case Common::Settings::FolderSortBy::None: return "none";
    }
    return "name";
}

Common::Settings::FolderSortDirection DefaultFolderSortDirection(Common::Settings::FolderSortBy sortBy) noexcept
{
    switch (sortBy)
    {
        case Common::Settings::FolderSortBy::Time:
        case Common::Settings::FolderSortBy::Size: return Common::Settings::FolderSortDirection::Descending;
        case Common::Settings::FolderSortBy::Name:
        case Common::Settings::FolderSortBy::Extension:
        case Common::Settings::FolderSortBy::Attributes:
        case Common::Settings::FolderSortBy::None: return Common::Settings::FolderSortDirection::Ascending;
    }
    return Common::Settings::FolderSortDirection::Ascending;
}

Common::Settings::FolderSortDirection ParseFolderSortDirection(std::string_view direction) noexcept
{
    if (direction == "descending")
    {
        return Common::Settings::FolderSortDirection::Descending;
    }
    return Common::Settings::FolderSortDirection::Ascending;
}

const char* FolderSortDirectionToString(Common::Settings::FolderSortDirection direction) noexcept
{
    switch (direction)
    {
        case Common::Settings::FolderSortDirection::Ascending: return "ascending";
        case Common::Settings::FolderSortDirection::Descending: return "descending";
    }
    return "ascending";
}

void ParseFolders(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* folders = yyjson_obj_get(root, "folders");
    if (! folders || ! yyjson_is_obj(folders))
    {
        return;
    }

    Common::Settings::FoldersSettings folderSettings;

    const auto activeText = GetString(folders, "active");
    if (activeText)
    {
        folderSettings.active = Utf16FromUtf8(*activeText);
    }

    yyjson_val* layout = GetObj(folders, "layout");
    if (layout)
    {
        double splitRatio = static_cast<double>(folderSettings.layout.splitRatio);
        if (GetDouble(layout, "splitRatio", splitRatio))
        {
            splitRatio                       = std::clamp(splitRatio, 0.0, 1.0);
            folderSettings.layout.splitRatio = static_cast<float>(splitRatio);
        }

        if (const auto zoomedPaneText = GetString(layout, "zoomedPane"))
        {
            std::wstring zoomedPane = Utf16FromUtf8(*zoomedPaneText);
            if (! zoomedPane.empty())
            {
                folderSettings.layout.zoomedPane = std::move(zoomedPane);
            }
        }

        double zoomRestoreSplitRatio = 0.0;
        if (GetDouble(layout, "zoomRestoreSplitRatio", zoomRestoreSplitRatio))
        {
            zoomRestoreSplitRatio                       = std::clamp(zoomRestoreSplitRatio, 0.0, 1.0);
            folderSettings.layout.zoomRestoreSplitRatio = static_cast<float>(zoomRestoreSplitRatio);
        }
    }

    GetBool(folders, "showHiddenFiles", folderSettings.showHiddenFiles);
    GetBool(folders, "showSystemFiles", folderSettings.showSystemFiles);

    uint32_t historyMax = folderSettings.historyMax;
    GetUInt32(folders, "historyMax", historyMax);
    historyMax                = std::clamp(historyMax, 1u, 50u);
    folderSettings.historyMax = historyMax;

    yyjson_val* historyArr = GetArr(folders, "history");
    if (historyArr)
    {
        const size_t histCount = yyjson_arr_size(historyArr);
        folderSettings.history.reserve(std::min(histCount, static_cast<size_t>(historyMax)));

        for (size_t h = 0; h < histCount && folderSettings.history.size() < static_cast<size_t>(historyMax); ++h)
        {
            yyjson_val* hv = yyjson_arr_get(historyArr, h);
            if (! hv || ! yyjson_is_str(hv))
            {
                continue;
            }

            const char* hvStr = yyjson_get_str(hv);
            if (! hvStr)
            {
                continue;
            }

            const std::wstring hvWide = Utf16FromUtf8(hvStr);
            if (hvWide.empty())
            {
                continue;
            }

            folderSettings.history.push_back(std::filesystem::path(hvWide));
        }

        NormalizeHistory(folderSettings.history, static_cast<size_t>(historyMax));
    }

    yyjson_val* historyFiltersArr = GetArr(folders, "historyFilters");
    if (historyFiltersArr && ! folderSettings.history.empty())
    {
        struct ParsedFilter
        {
            std::filesystem::path path;
            bool enabled = false;
            std::wstring text;
        };

        std::vector<ParsedFilter> parsed;

        const size_t count = yyjson_arr_size(historyFiltersArr);
        parsed.reserve(std::min(count, static_cast<size_t>(historyMax)));

        for (size_t i = 0; i < count && parsed.size() < static_cast<size_t>(historyMax); ++i)
        {
            yyjson_val* item = yyjson_arr_get(historyFiltersArr, i);
            if (! item || ! yyjson_is_obj(item))
            {
                continue;
            }

            const auto pathText = GetString(item, "path");
            if (! pathText)
            {
                continue;
            }

            const std::wstring pathWide = Utf16FromUtf8(*pathText);
            if (pathWide.empty())
            {
                continue;
            }

            ParsedFilter filter{};
            filter.path = std::filesystem::path(pathWide);
            GetBool(item, "enabled", filter.enabled);

            if (const auto textText = GetString(item, "text"))
            {
                filter.text = Utf16FromUtf8(*textText);
            }

            if (! filter.enabled && filter.text.empty())
            {
                continue;
            }

            parsed.push_back(std::move(filter));
        }

        folderSettings.historyFilters.reserve(folderSettings.history.size());
        for (const auto& historyPath : folderSettings.history)
        {
            const auto it = std::find_if(
                parsed.begin(), parsed.end(), [&](const ParsedFilter& filter) noexcept { return OrdinalString::EqualsNoCasePath(filter.path, historyPath); });
            if (it == parsed.end())
            {
                continue;
            }

            Common::Settings::FolderHistoryFilterState state{};
            state.path    = historyPath;
            state.enabled = it->enabled;
            state.text    = it->text;
            if (! state.enabled && state.text.empty())
            {
                continue;
            }

            folderSettings.historyFilters.push_back(std::move(state));
        }
    }

    yyjson_val* items = GetArr(folders, "items");
    if (! items)
    {
        return;
    }

    const size_t count = yyjson_arr_size(items);
    folderSettings.items.reserve(count);

    for (size_t i = 0; i < count; ++i)
    {
        yyjson_val* item = yyjson_arr_get(items, i);
        if (! item || ! yyjson_is_obj(item))
        {
            continue;
        }

        const auto slotText    = GetString(item, "slot");
        const auto currentText = GetString(item, "current");
        if (! slotText || ! currentText)
        {
            continue;
        }

        Common::Settings::FolderPane pane;
        pane.slot = Utf16FromUtf8(*slotText);
        if (pane.slot.empty())
        {
            continue;
        }

        const std::wstring currentWide = Utf16FromUtf8(*currentText);
        if (currentWide.empty())
        {
            continue;
        }
        pane.current = std::filesystem::path(currentWide);

        yyjson_val* view = GetObj(item, "view");
        if (view)
        {
            const auto displayText = GetString(view, "display");
            if (displayText)
            {
                pane.view.display = ParseFolderDisplayMode(*displayText);
            }

            const auto sortByText = GetString(view, "sortBy");
            if (sortByText)
            {
                pane.view.sortBy = ParseFolderSortBy(*sortByText);
            }

            bool sawSortDirection        = false;
            const auto sortDirectionText = GetString(view, "sortDirection");
            if (sortDirectionText)
            {
                pane.view.sortDirection = ParseFolderSortDirection(*sortDirectionText);
                sawSortDirection        = true;
            }
            if (! sawSortDirection)
            {
                pane.view.sortDirection = DefaultFolderSortDirection(pane.view.sortBy);
            }

            yyjson_val* fileExtensionsVisible = yyjson_obj_get(view, "fileExtensionsVisible");
            if (fileExtensionsVisible && yyjson_is_bool(fileExtensionsVisible))
            {
                pane.view.fileExtensionsVisible = yyjson_get_bool(fileExtensionsVisible);
            }

            yyjson_val* thumbnailSizeDip = yyjson_obj_get(view, "thumbnailSizeDip");
            if (thumbnailSizeDip && yyjson_is_uint(thumbnailSizeDip))
            {
                pane.view.thumbnailSizeDip = Common::Settings::Thumbnail::NormalizeSizeDip(static_cast<uint32_t>(yyjson_get_uint(thumbnailSizeDip)));
            }

            yyjson_val* thumbnailsVisible = yyjson_obj_get(view, "thumbnailsVisible");
            if (thumbnailsVisible && yyjson_is_bool(thumbnailsVisible))
            {
                pane.view.thumbnailsVisible = yyjson_get_bool(thumbnailsVisible);
                if (pane.view.thumbnailsVisible)
                {
                    pane.view.display           = Common::Settings::FolderDisplayMode::Thumbnails;
                    pane.view.thumbnailsVisible = false;
                }
            }

            yyjson_val* navigationBarVisible = yyjson_obj_get(view, "navigationBarVisible");
            if (navigationBarVisible && yyjson_is_bool(navigationBarVisible))
            {
                pane.view.navigationBarVisible = yyjson_get_bool(navigationBarVisible);
            }

            yyjson_val* filterBarVisible = yyjson_obj_get(view, "filterBarVisible");
            if (filterBarVisible && yyjson_is_bool(filterBarVisible))
            {
                pane.view.filterBarVisible = yyjson_get_bool(filterBarVisible);
            }

            yyjson_val* statusBarVisible = yyjson_obj_get(view, "statusBarVisible");
            if (statusBarVisible && yyjson_is_bool(statusBarVisible))
            {
                pane.view.statusBarVisible = yyjson_get_bool(statusBarVisible);
            }
        }

        folderSettings.items.push_back(std::move(pane));
    }

    if (! folderSettings.items.empty())
    {
        if (folderSettings.active.empty())
        {
            folderSettings.active = folderSettings.items.front().slot;
        }
        out.folders = std::move(folderSettings);
    }
}

Common::Settings::MonitorFilterPreset ParsePreset(std::string_view preset)
{
    if (preset == "errorsOnly")
    {
        return Common::Settings::MonitorFilterPreset::ErrorsOnly;
    }
    if (preset == "errorsWarnings")
    {
        return Common::Settings::MonitorFilterPreset::ErrorsWarnings;
    }
    if (preset == "allTypes")
    {
        return Common::Settings::MonitorFilterPreset::AllTypes;
    }
    return Common::Settings::MonitorFilterPreset::Custom;
}

const char* PresetToString(Common::Settings::MonitorFilterPreset preset)
{
    switch (preset)
    {
        case Common::Settings::MonitorFilterPreset::ErrorsOnly: return "errorsOnly";
        case Common::Settings::MonitorFilterPreset::ErrorsWarnings: return "errorsWarnings";
        case Common::Settings::MonitorFilterPreset::AllTypes: return "allTypes";
        case Common::Settings::MonitorFilterPreset::Custom: return "custom";
    }
    return "custom";
}

Common::Settings::ReducedMotionMode ParseReducedMotionMode(std::string_view value) noexcept
{
    if (value == "on")
    {
        return Common::Settings::ReducedMotionMode::On;
    }
    if (value == "off")
    {
        return Common::Settings::ReducedMotionMode::Off;
    }
    return Common::Settings::ReducedMotionMode::System;
}

const char* ReducedMotionModeToString(Common::Settings::ReducedMotionMode mode) noexcept
{
    switch (mode)
    {
        case Common::Settings::ReducedMotionMode::On: return "on";
        case Common::Settings::ReducedMotionMode::Off: return "off";
        case Common::Settings::ReducedMotionMode::System: return "system";
    }
    return "system";
}

Common::Settings::WindowBackdropMode ParseWindowBackdropMode(std::string_view value) noexcept
{
    if (value == "none")
    {
        return Common::Settings::WindowBackdropMode::None;
    }
    if (value == "mica")
    {
        return Common::Settings::WindowBackdropMode::Mica;
    }
    if (value == "micaAlt")
    {
        return Common::Settings::WindowBackdropMode::MicaAlt;
    }
    if (value == "acrylic")
    {
        return Common::Settings::WindowBackdropMode::Acrylic;
    }
    return Common::Settings::WindowBackdropMode::Default;
}

const char* WindowBackdropModeToString(Common::Settings::WindowBackdropMode mode) noexcept
{
    switch (mode)
    {
        case Common::Settings::WindowBackdropMode::None: return "none";
        case Common::Settings::WindowBackdropMode::Mica: return "mica";
        case Common::Settings::WindowBackdropMode::MicaAlt: return "micaAlt";
        case Common::Settings::WindowBackdropMode::Acrylic: return "acrylic";
        case Common::Settings::WindowBackdropMode::Default: return "default";
    }
    return "default";
}

bool IsValidLanguagePreference(std::string_view value) noexcept
{
    if (value == "system")
    {
        return true;
    }

    size_t segmentStart = 0;
    size_t segmentIndex = 0;
    while (segmentStart <= value.size())
    {
        const size_t separator     = value.find('-', segmentStart);
        const size_t segmentEnd    = (separator == std::string_view::npos) ? value.size() : separator;
        const size_t segmentLength = segmentEnd - segmentStart;
        if (segmentIndex == 0)
        {
            if (segmentLength < 2 || segmentLength > 3)
            {
                return false;
            }
        }
        else if (segmentLength < 2 || segmentLength > 8)
        {
            return false;
        }

        for (size_t index = segmentStart; index < segmentEnd; ++index)
        {
            const char ch      = value[index];
            const bool isAlpha = (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');
            const bool isDigit = (ch >= '0' && ch <= '9');
            if (segmentIndex == 0 ? ! isAlpha : (! isAlpha && ! isDigit))
            {
                return false;
            }
        }

        if (separator == std::string_view::npos)
        {
            return true;
        }

        segmentStart = separator + 1;
        ++segmentIndex;
    }

    return false;
}

void ParseMonitor(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* monitor = yyjson_obj_get(root, "monitor");
    if (! monitor || ! yyjson_is_obj(monitor))
    {
        return;
    }

    Common::Settings::MonitorSettings settings;

    yyjson_val* menu = GetObj(monitor, "menu");
    if (menu)
    {
        GetBool(menu, "toolbarVisible", settings.menu.toolbarVisible);
        GetBool(menu, "lineNumbersVisible", settings.menu.lineNumbersVisible);
        GetBool(menu, "alwaysOnTop", settings.menu.alwaysOnTop);
        GetBool(menu, "showIds", settings.menu.showIds);
        GetBool(menu, "autoScroll", settings.menu.autoScroll);
    }

    yyjson_val* filter = GetObj(monitor, "filter");
    if (filter)
    {
        GetUInt32(filter, "mask", settings.filter.mask);
        settings.filter.mask &= 63u;

        const auto preset = GetString(filter, "preset");
        if (preset)
        {
            settings.filter.preset = ParsePreset(*preset);
        }

        switch (settings.filter.preset)
        {
            case Common::Settings::MonitorFilterPreset::ErrorsOnly: settings.filter.mask = 0x02u; break;
            case Common::Settings::MonitorFilterPreset::ErrorsWarnings: settings.filter.mask = 0x06u; break;
            case Common::Settings::MonitorFilterPreset::AllTypes: settings.filter.mask = 0x3Fu; break;
            case Common::Settings::MonitorFilterPreset::Custom:
            default: break;
        }
    }

    yyjson_val* retention = GetObj(monitor, "retention");
    if (retention)
    {
        GetUInt32(retention, "maxQueuedEvents", settings.retention.maxQueuedEvents);
        GetUInt32(retention, "maxRetainedLines", settings.retention.maxRetainedLines);
        GetUInt64(retention, "maxRetainedTextBytes", settings.retention.maxRetainedTextBytes);
        GetUInt32(retention, "maxSearchMatches", settings.retention.maxSearchMatches);

        settings.retention.maxQueuedEvents  = std::clamp(settings.retention.maxQueuedEvents, 200u, 1'000'000u);
        settings.retention.maxRetainedLines = std::clamp(settings.retention.maxRetainedLines, 1'000u, 5'000'000u);
        settings.retention.maxRetainedTextBytes =
            std::clamp<uint64_t>(settings.retention.maxRetainedTextBytes, 1u * 1024u * 1024u, 4ull * 1024u * 1024u * 1024u);
        settings.retention.maxSearchMatches = std::clamp(settings.retention.maxSearchMatches, 1'000u, 1'000'000u);
    }

    out.monitor = std::move(settings);
}

void ParseMainMenu(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* mainMenu = yyjson_obj_get(root, "mainMenu");
    if (! mainMenu || ! yyjson_is_obj(mainMenu))
    {
        return;
    }

    Common::Settings::MainMenuState state;
    GetBool(mainMenu, "menuBarVisible", state.menuBarVisible);
    GetBool(mainMenu, "functionBarVisible", state.functionBarVisible);
    out.mainMenu = std::move(state);
}

void ParseStartup(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* startup = yyjson_obj_get(root, "startup");
    if (! startup || ! yyjson_is_obj(startup))
    {
        return;
    }

    Common::Settings::StartupSettings settings;
    GetBool(startup, "showSplash", settings.showSplash);
    out.startup = std::move(settings);
}

void ParseUi(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* ui = yyjson_obj_get(root, "ui");
    if (! ui || ! yyjson_is_obj(ui))
    {
        return;
    }

    Common::Settings::UiSettings settings;
    GetBool(ui, "compactMode", settings.compactMode);

    if (const auto reducedMotion = GetString(ui, "reducedMotion"); reducedMotion.has_value())
    {
        settings.reducedMotion = ParseReducedMotionMode(*reducedMotion);
    }

    if (const auto windowBackdrop = GetString(ui, "windowBackdrop"); windowBackdrop.has_value())
    {
        settings.windowBackdrop = ParseWindowBackdropMode(*windowBackdrop);
    }
    if (const auto language = GetString(ui, "language"); language.has_value())
    {
        if (IsValidLanguagePreference(*language))
        {
            settings.language = Utf16FromUtf8(*language);
        }
        else
        {
            static std::once_flag loggedInvalidLanguage;
            std::call_once(loggedInvalidLanguage, [&] {
                Debug::Warning(L"Invalid persisted ui.language value '{}' ignored; falling back to System Language.", Utf16FromUtf8(*language).c_str());
            });
        }
    }

    out.ui = std::move(settings);
}

void ParseMouse(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* mouse = yyjson_obj_get(root, "mouse");
    if (! mouse || ! yyjson_is_obj(mouse))
    {
        return;
    }

    Common::Settings::MouseSettings settings;
    if (yyjson_obj_get(mouse, "focusFollowsPointer"))
    {
        GetBool(mouse, "focusFollowsPointer", settings.focusFollowsPointer);
    }
    if (yyjson_obj_get(mouse, "focusFollowsPointerWhenTerminalOpen"))
    {
        GetBool(mouse, "focusFollowsPointerWhenTerminalOpen", settings.focusFollowsPointerWhenTerminalOpen);
    }
    out.mouse = settings;
}

HRESULT ParseConnections(yyjson_val* root,
                         Common::Settings::Settings& out,
                         bool allowIdMigration,
                         std::vector<Common::Settings::ConnectionProfileIdMigration>* migrations)
{
    yyjson_val* connections = yyjson_obj_get(root, "connections");
    if (! connections || ! yyjson_is_obj(connections))
    {
        return S_OK;
    }

    Common::Settings::ConnectionsSettings settings;

    if (yyjson_val* v = yyjson_obj_get(connections, "bypassWindowsHello"); v && yyjson_is_bool(v))
    {
        settings.bypassWindowsHello = yyjson_get_bool(v) != 0;
    }

    if (yyjson_val* v = yyjson_obj_get(connections, "allowInsecureTlsInAutomation"); v && yyjson_is_bool(v))
    {
        settings.allowInsecureTlsInAutomation = yyjson_get_bool(v) != 0;
    }

    const auto parseTimeoutValue = [&](yyjson_val* v, uint64_t defaultValue) noexcept -> uint64_t
    {
        if (! v)
        {
            return defaultValue;
        }

        if (yyjson_is_uint(v))
        {
            return yyjson_get_uint(v);
        }
        if (yyjson_is_int(v))
        {
            const int64_t signedValue = yyjson_get_int(v);
            return signedValue < 0 ? 0u : static_cast<uint64_t>(signedValue);
        }

        return defaultValue;
    };

    if (yyjson_val* timeoutVal = yyjson_obj_get(connections, "windowsHelloReauthTimeoutMinute"); timeoutVal)
    {
        const uint64_t timeoutMinutes            = parseTimeoutValue(timeoutVal, settings.windowsHelloReauthTimeoutMinute);
        settings.windowsHelloReauthTimeoutMinute = static_cast<uint32_t>(std::min<uint64_t>(timeoutMinutes, 0xFFFFFFFFull));
    }
    else if (yyjson_val* legacyTimeoutVal = yyjson_obj_get(connections, "windowsHelloReauthTimeoutMs"); legacyTimeoutVal)
    {
        // Backward compatibility: accept old millisecond key.
        const uint64_t timeoutMs      = parseTimeoutValue(legacyTimeoutVal, static_cast<uint64_t>(settings.windowsHelloReauthTimeoutMinute) * 60'000ull);
        const uint64_t timeoutMinutes = timeoutMs / 60'000ull;
        settings.windowsHelloReauthTimeoutMinute = static_cast<uint32_t>(std::min<uint64_t>(timeoutMinutes, 0xFFFFFFFFull));
    }

    yyjson_val* items = GetArr(connections, "items");

    const auto trimWhitespace = [](std::wstring_view text) -> std::wstring
    {
        size_t start = 0;
        while (start < text.size() && std::iswspace(static_cast<wint_t>(text[start])) != 0)
        {
            ++start;
        }

        size_t end = text.size();
        while (end > start && std::iswspace(static_cast<wint_t>(text[end - 1])) != 0)
        {
            --end;
        }

        return std::wstring(text.substr(start, end - start));
    };

    const auto normalizeNameKey = [](std::wstring_view text) -> std::wstring
    {
        std::wstring key;
        key.reserve(text.size());
        for (const wchar_t ch : text)
        {
            key.push_back(static_cast<wchar_t>(std::towlower(ch)));
        }
        return key;
    };

    if (items)
    {
        const size_t count = yyjson_arr_size(items);
        settings.items.reserve(count);

        for (size_t i = 0; i < count; ++i)
        {
            yyjson_val* item = yyjson_arr_get(items, i);
            if (! item || ! yyjson_is_obj(item))
            {
                continue;
            }

            Common::Settings::ConnectionProfile profile;

            if (const auto idText = GetString(item, "id"); idText.has_value())
            {
                profile.id = Utf16FromUtf8(*idText);
            }
            if (const auto nameText = GetString(item, "name"); nameText.has_value())
            {
                profile.name = trimWhitespace(Utf16FromUtf8(*nameText));
            }
            if (const auto pluginIdText = GetString(item, "pluginId"); pluginIdText.has_value())
            {
                profile.pluginId = Utf16FromUtf8(*pluginIdText);
            }
            if (const auto hostText = GetString(item, "host"); hostText.has_value())
            {
                profile.host = Utf16FromUtf8(*hostText);
            }

            if (yyjson_val* v = yyjson_obj_get(item, "port"); v && yyjson_is_uint(v))
            {
                profile.port = static_cast<uint32_t>(yyjson_get_uint(v));
            }

            if (const auto initialPathText = GetString(item, "initialPath"); initialPathText.has_value())
            {
                profile.initialPath = Utf16FromUtf8(*initialPathText);
            }
            if (profile.initialPath.empty())
            {
                profile.initialPath = L"/";
            }

            if (const auto userNameText = GetString(item, "userName"); userNameText.has_value())
            {
                profile.userName = Utf16FromUtf8(*userNameText);
            }

            if (const auto authModeText = GetString(item, "authMode"); authModeText.has_value())
            {
                profile.authMode = ParseConnectionAuthMode(*authModeText);
            }

            if (yyjson_val* v = yyjson_obj_get(item, "savePassword"); v && yyjson_is_bool(v))
            {
                profile.savePassword = yyjson_get_bool(v) != 0;
            }
            if (yyjson_val* v = yyjson_obj_get(item, "requireWindowsHello"); v && yyjson_is_bool(v))
            {
                profile.requireWindowsHello = yyjson_get_bool(v) != 0;
            }

            if (yyjson_val* v = yyjson_obj_get(item, "extra"))
            {
                static_cast<void>(ConvertYyjsonToJsonValue(v, profile.extra));
            }

            const bool hostRequired = profile.pluginId != L"builtin/file-system-s3" && profile.pluginId != L"builtin/file-system-s3table" &&
                                      profile.pluginId != L"builtin/file-system-onedrive-personal" &&
                                      profile.pluginId != L"builtin/file-system-onedrive-business" && profile.pluginId != L"builtin/file-system-gdrive";
            if (profile.name.empty() || profile.pluginId.empty() || (hostRequired && profile.host.empty()))
            {
                continue;
            }

            settings.items.push_back(std::move(profile));
        }
    }

    if (! settings.items.empty())
    {
        std::unordered_set<std::wstring> usedNames;
        usedNames.reserve(settings.items.size());

        for (auto& profile : settings.items)
        {
            profile.name = trimWhitespace(profile.name);

            for (auto& ch : profile.name)
            {
                if (ch == L'/' || ch == L'\\')
                {
                    ch = L'-';
                }
            }

            if (profile.name.empty())
            {
                continue;
            }

            const std::wstring base = profile.name;
            std::wstring unique     = base;
            if (usedNames.contains(normalizeNameKey(unique)))
            {
                for (int suffix = 2; suffix < 10'000; ++suffix)
                {
                    unique = std::format(L"{} ({})", base, suffix);
                    if (! usedNames.contains(normalizeNameKey(unique)))
                    {
                        break;
                    }
                }
            }

            usedNames.insert(normalizeNameKey(unique));
            profile.name = std::move(unique);
        }
    }

    std::unordered_map<std::wstring, size_t> normalizedIdCounts;
    normalizedIdCounts.reserve(settings.items.size());
    for (const auto& profile : settings.items)
    {
        std::wstring canonicalId;
        if (SUCCEEDED(Common::Settings::NormalizeConnectionProfileId(profile.id, canonicalId)))
        {
            ++normalizedIdCounts[canonicalId];
        }
    }

    std::unordered_set<std::wstring> usedIds;
    usedIds.reserve(settings.items.size());
    bool migratedIds = false;
    for (auto& profile : settings.items)
    {
        std::wstring canonicalId;
        const HRESULT normalizeHr = Common::Settings::NormalizeConnectionProfileId(profile.id, canonicalId);
        const bool canonical      = SUCCEEDED(normalizeHr) && canonicalId == profile.id && canonicalId != Common::Settings::kQuickConnectConnectionId &&
                                    normalizedIdCounts[canonicalId] == 1u && ! usedIds.contains(canonicalId);
        if (canonical)
        {
            usedIds.insert(std::move(canonicalId));
            continue;
        }

        if (! allowIdMigration)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        Common::Settings::ConnectionProfileIdMigration migration{
            .profileName                 = profile.name,
            .previousId                  = profile.id,
            .savedSecretReferenceCleared = profile.savePassword,
        };
        do
        {
            const HRESULT createHr = Common::Settings::CreateConnectionProfileId(migration.replacementId);
            if (FAILED(createHr))
            {
                return createHr;
            }
        } while (migration.replacementId == Common::Settings::kQuickConnectConnectionId || usedIds.contains(migration.replacementId));

        profile.id           = migration.replacementId;
        profile.savePassword = false;
        usedIds.insert(profile.id);
        migratedIds = true;
        if (migrations)
        {
            migrations->push_back(std::move(migration));
        }
    }

    const Common::Settings::ConnectionsSettings defaults;
    const bool hasNonDefaultGlobals =
        settings.bypassWindowsHello != defaults.bypassWindowsHello || settings.windowsHelloReauthTimeoutMinute != defaults.windowsHelloReauthTimeoutMinute;

    if (! settings.items.empty() || hasNonDefaultGlobals)
    {
        out.connections = std::move(settings);
    }
    return migratedIds ? S_FALSE : S_OK;
}

template <typename Targets, typename Visit> bool VisitConfirmationFields(Targets& targets, Visit visit) noexcept
{
    return visit("copy", targets.copy) && visit("move", targets.move) && visit("paste", targets.paste) && visit("dragDrop", targets.dragDrop) &&
           visit("delete", targets.deleteItems);
}

void ParseConfirmations(yyjson_val* root, Common::Settings::Settings& out) noexcept
{
    yyjson_val* confirmations = yyjson_obj_get(root, "confirmations");
    if (! yyjson_is_obj(confirmations))
    {
        return;
    }
    yyjson_val* confirmOn = yyjson_obj_get(confirmations, "confirmOn");
    if (! yyjson_is_obj(confirmOn))
    {
        return;
    }

    Common::Settings::ConfirmationSettings settings;
    VisitConfirmationFields(settings.confirmOn,
                            [confirmOn](const char* key, bool& target) noexcept
    {
        if (yyjson_val* value = yyjson_obj_get(confirmOn, key); yyjson_is_bool(value))
            target = yyjson_get_bool(value);
        return true;
    });
    if (Common::Settings::HasNonDefaultConfirmationSettings(settings))
    {
        out.confirmations = settings;
    }
}

void ParseFileOperations(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* fileOperations = yyjson_obj_get(root, "fileOperations");
    if (! fileOperations || ! yyjson_is_obj(fileOperations))
    {
        return;
    }

    Common::Settings::FileOperationsSettings settings;
    GetBool(fileOperations, "autoDismissSuccess", settings.autoDismissSuccess);
    GetBool(fileOperations, "showInformationalNotes", settings.showInformationalNotes);
    GetBool(fileOperations, "mirrorDecisionsInPane", settings.mirrorDecisionsInPane);
    GetBool(fileOperations, "popupFooterOnly", settings.popupFooterOnly);
    GetBool(fileOperations, "popupCompactDensity", settings.popupCompactDensity);
    GetBool(fileOperations, "popupThroughputExpanded", settings.popupThroughputExpanded);
    GetBool(fileOperations, "queueNewTasks", settings.queueNewTasks);
    GetBool(fileOperations, "verifyAfterCopy", settings.verifyAfterCopy);
    if (const auto value = GetString(fileOperations, "copyLinkPolicy"))
    {
        if (value.value() == "preserve")
            settings.copyLinkPolicy = Common::Settings::FileOperationsCopyLinkPolicy::Preserve;
        else if (value.value() == "skip")
            settings.copyLinkPolicy = Common::Settings::FileOperationsCopyLinkPolicy::Skip;
    }
    GetBool(fileOperations, "diagnosticsInfoEnabled", settings.diagnosticsInfoEnabled);
    GetBool(fileOperations, "diagnosticsDebugEnabled", settings.diagnosticsDebugEnabled);

    uint32_t maxParallelTransfers = settings.maxParallelTransfers;
    if (GetUInt32(fileOperations, "maxParallelTransfers", maxParallelTransfers))
    {
        settings.maxParallelTransfers = std::clamp(maxParallelTransfers, 1u, 16u);
    }
    uint32_t crossFsBridgeBufferSizeKB = settings.crossFsBridgeBufferSizeKB;
    if (GetUInt32(fileOperations, "crossFsBridgeBufferSizeKB", crossFsBridgeBufferSizeKB))
    {
        settings.crossFsBridgeBufferSizeKB = std::clamp(crossFsBridgeBufferSizeKB, 512u, 16384u);
    }

    uint64_t defaultBandwidthLimitBytesPerSecond = settings.defaultBandwidthLimitBytesPerSecond;
    if (GetUInt64(fileOperations, "defaultBandwidthLimitBytesPerSecond", defaultBandwidthLimitBytesPerSecond))
    {
        settings.defaultBandwidthLimitBytesPerSecond = defaultBandwidthLimitBytesPerSecond;
    }

    uint32_t maxDiagnosticsLogFiles = settings.maxDiagnosticsLogFiles;
    if (GetUInt32(fileOperations, "maxDiagnosticsLogFiles", maxDiagnosticsLogFiles))
    {
        settings.maxDiagnosticsLogFiles = maxDiagnosticsLogFiles;
    }

    uint32_t maxIssueReportFiles = 0;
    if (GetUInt32(fileOperations, "maxIssueReportFiles", maxIssueReportFiles))
    {
        settings.maxIssueReportFiles = maxIssueReportFiles;
    }

    uint32_t maxDiagnosticsInMemory = 0;
    if (GetUInt32(fileOperations, "maxDiagnosticsInMemory", maxDiagnosticsInMemory))
    {
        settings.maxDiagnosticsInMemory = maxDiagnosticsInMemory;
    }

    uint32_t maxDiagnosticsPerFlush = 0;
    if (GetUInt32(fileOperations, "maxDiagnosticsPerFlush", maxDiagnosticsPerFlush))
    {
        settings.maxDiagnosticsPerFlush = maxDiagnosticsPerFlush;
    }

    uint32_t diagnosticsFlushIntervalMs = 0;
    if (GetUInt32(fileOperations, "diagnosticsFlushIntervalMs", diagnosticsFlushIntervalMs))
    {
        settings.diagnosticsFlushIntervalMs = diagnosticsFlushIntervalMs;
    }

    uint32_t diagnosticsCleanupIntervalMs = 0;
    if (GetUInt32(fileOperations, "diagnosticsCleanupIntervalMs", diagnosticsCleanupIntervalMs))
    {
        settings.diagnosticsCleanupIntervalMs = diagnosticsCleanupIntervalMs;
    }

    if (const auto issuesPaneSortColumnId = GetString(fileOperations, "issuesPaneSortColumnId"); issuesPaneSortColumnId.has_value())
    {
        settings.issuesPaneSortColumnId = Utf16FromUtf8(issuesPaneSortColumnId.value());
    }
    GetBool(fileOperations, "issuesPaneSortDescending", settings.issuesPaneSortDescending);

    ParseGridColumnLayout(
        fileOperations, "issuesPaneGridLayout", settings.issuesPaneGridLayout, [](std::string_view columnId) noexcept { return Utf16FromUtf8(columnId); });

    if (yyjson_val* roots = yyjson_obj_get(fileOperations, "verifiedSmbDeleteSourceRoots"); yyjson_is_arr(roots))
    {
        yyjson_arr_iter iterator = yyjson_arr_iter_with(roots);
        while (yyjson_val* entry = yyjson_arr_iter_next(&iterator))
        {
            const auto path             = GetString(entry, "path");
            const auto indexText        = GetString(entry, "directoryFileIndex");
            uint32_t volumeSerialNumber = 0u;
            if (! path.has_value() || path.value().empty() || ! indexText.has_value() || indexText.value().size() != 16u ||
                ! GetUInt32(entry, "volumeSerialNumber", volumeSerialNumber) || volumeSerialNumber == 0u)
                continue;

            uint64_t directoryFileIndex = 0u;
            const auto hex              = indexText.value();
            const auto [end, error]     = std::from_chars(hex.data(), hex.data() + hex.size(), directoryFileIndex, 16);
            if (error == std::errc{} && end == hex.data() + hex.size() && directoryFileIndex != 0u)
            {
                settings.verifiedSmbDeleteSourceRoots.push_back({Utf16FromUtf8(path.value()), volumeSerialNumber, directoryFileIndex});
            }
        }
    }

    out.fileOperations = std::move(settings);
}

void ParseCompareDirectories(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* compare = yyjson_obj_get(root, "compareDirectories");
    if (! compare || ! yyjson_is_obj(compare))
    {
        return;
    }

    Common::Settings::CompareDirectoriesSettings settings;
    GetBool(compare, "compareSize", settings.compareSize);
    GetBool(compare, "compareDateTime", settings.compareDateTime);
    GetBool(compare, "compareAttributes", settings.compareAttributes);
    GetBool(compare, "compareContent", settings.compareContent);
    GetBool(compare, "compareSubdirectories", settings.compareSubdirectories);
    GetBool(compare, "compareSubdirectoryAttributes", settings.compareSubdirectoryAttributes);
    GetBool(compare, "selectSubdirsOnlyInOnePane", settings.selectSubdirsOnlyInOnePane);
    GetBool(compare, "ignoreFiles", settings.ignoreFiles);
    GetBool(compare, "ignoreDirectories", settings.ignoreDirectories);
    GetBool(compare, "keepIdenticalItems", settings.keepIdenticalItems);
    GetBool(compare, "showIdenticalItems", settings.showIdenticalItems);

    // Backward/compat normalization: "show identical" implies the session must retain identical entries.
    if (settings.showIdenticalItems)
    {
        settings.keepIdenticalItems = true;
    }

    uint32_t contentCompareWorkerCount = 0;
    if (GetUInt32(compare, "contentCompareWorkerCount", contentCompareWorkerCount))
    {
        settings.contentCompareWorkerCount = std::clamp(contentCompareWorkerCount, 0u, 4u);
    }

    if (const auto ignoreFilesPatterns = GetString(compare, "ignoreFilesPatterns"))
    {
        settings.ignoreFilesPatterns = Utf16FromUtf8(ignoreFilesPatterns.value());
    }
    if (const auto ignoreDirectoriesPatterns = GetString(compare, "ignoreDirectoriesPatterns"))
    {
        settings.ignoreDirectoriesPatterns = Utf16FromUtf8(ignoreDirectoriesPatterns.value());
    }

    const Common::Settings::CompareDirectoriesSettings defaults{};
    const bool hasNonDefault =
        settings.compareSize != defaults.compareSize || settings.compareDateTime != defaults.compareDateTime ||
        settings.compareAttributes != defaults.compareAttributes || settings.compareContent != defaults.compareContent ||
        settings.compareSubdirectories != defaults.compareSubdirectories || settings.compareSubdirectoryAttributes != defaults.compareSubdirectoryAttributes ||
        settings.selectSubdirsOnlyInOnePane != defaults.selectSubdirsOnlyInOnePane || settings.ignoreFiles != defaults.ignoreFiles ||
        settings.ignoreDirectories != defaults.ignoreDirectories || settings.keepIdenticalItems != defaults.keepIdenticalItems ||
        settings.showIdenticalItems != defaults.showIdenticalItems || settings.contentCompareWorkerCount != defaults.contentCompareWorkerCount ||
        ! settings.ignoreFilesPatterns.empty() || ! settings.ignoreDirectoriesPatterns.empty();

    if (hasNonDefault)
    {
        out.compareDirectories = std::move(settings);
    }
}

void ParseHotPaths(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* hotPaths = yyjson_obj_get(root, "hotPaths");
    if (! hotPaths || ! yyjson_is_obj(hotPaths))
    {
        return;
    }

    Common::Settings::HotPathsSettings settings;
    GetBool(hotPaths, "openPrefsOnAssign", settings.openPrefsOnAssign);

    yyjson_val* slotsArr = yyjson_obj_get(hotPaths, "slots");
    if (slotsArr && yyjson_is_arr(slotsArr))
    {
        const size_t count = yyjson_arr_size(slotsArr);
        for (size_t i = 0; i < count && i < settings.slots.size(); ++i)
        {
            yyjson_val* slotVal = yyjson_arr_get(slotsArr, i);
            if (! slotVal || yyjson_is_null(slotVal))
            {
                settings.slots[i].reset();
                continue;
            }

            if (! yyjson_is_obj(slotVal))
            {
                continue;
            }

            Common::Settings::HotPathSlot slot;
            if (const auto path = GetString(slotVal, "path"))
            {
                slot.path = Utf16FromUtf8(path.value());
            }
            if (const auto label = GetString(slotVal, "label"))
            {
                slot.label = Utf16FromUtf8(label.value());
            }
            GetBool(slotVal, "showInMenu", slot.showInMenu);

            if (! slot.path.empty())
            {
                settings.slots[i] = std::move(slot);
            }
        }
    }

    bool hasAnySlot = false;
    for (const auto& slot : settings.slots)
    {
        if (slot.has_value())
        {
            hasAnySlot = true;
            break;
        }
    }

    if (hasAnySlot || settings.openPrefsOnAssign)
    {
        out.hotPaths = std::move(settings);
    }
}

void ParseSelectionMasks(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* selectionMasks = yyjson_obj_get(root, "selectionMasks");
    if (! selectionMasks || ! yyjson_is_obj(selectionMasks))
    {
        return;
    }

    Common::Settings::SelectionMasksSettings settings;

    constexpr size_t kMaxHistoryItems = 10u;
    auto parseHistory                 = [&](const char* key, std::vector<std::wstring>& dest)
    {
        yyjson_val* arr = yyjson_obj_get(selectionMasks, key);
        if (! arr || ! yyjson_is_arr(arr))
        {
            return;
        }

        const size_t count = yyjson_arr_size(arr);
        dest.reserve(std::min(count, kMaxHistoryItems));

        for (size_t i = 0; i < count && dest.size() < kMaxHistoryItems; ++i)
        {
            yyjson_val* v = yyjson_arr_get(arr, i);
            if (! v || ! yyjson_is_str(v))
            {
                continue;
            }

            const char* utf8 = yyjson_get_str(v);
            if (! utf8)
            {
                continue;
            }

            std::wstring value = Utf16FromUtf8(utf8);
            if (value.empty())
            {
                continue;
            }

            dest.push_back(std::move(value));
        }
    };

    parseHistory("selectHistory", settings.selectHistory);
    parseHistory("unselectHistory", settings.unselectHistory);
    parseHistory("filterHistory", settings.filterHistory);

    if (! settings.selectHistory.empty() || ! settings.unselectHistory.empty() || ! settings.filterHistory.empty())
    {
        out.selectionMasks = std::move(settings);
    }
}

Common::Settings::SearchNameMode ParseSearchNameMode(std::string_view mode) noexcept
{
    if (mode == "literal")
    {
        return Common::Settings::SearchNameMode::Literal;
    }
    if (mode == "regex")
    {
        return Common::Settings::SearchNameMode::Regex;
    }
    return Common::Settings::SearchNameMode::Wildcard;
}

const char* SearchNameModeToString(Common::Settings::SearchNameMode mode) noexcept
{
    switch (mode)
    {
        case Common::Settings::SearchNameMode::Wildcard: return "wildcard";
        case Common::Settings::SearchNameMode::Literal: return "literal";
        case Common::Settings::SearchNameMode::Regex: return "regex";
    }
    return "wildcard";
}

Common::Settings::SearchContentMode ParseSearchContentMode(std::string_view mode) noexcept
{
    if (mode == "literal")
    {
        return Common::Settings::SearchContentMode::TextLiteral;
    }
    if (mode == "regex")
    {
        return Common::Settings::SearchContentMode::TextRegex;
    }
    return Common::Settings::SearchContentMode::Disabled;
}

const char* SearchContentModeToString(Common::Settings::SearchContentMode mode) noexcept
{
    switch (mode)
    {
        case Common::Settings::SearchContentMode::Disabled: return "disabled";
        case Common::Settings::SearchContentMode::TextLiteral: return "literal";
        case Common::Settings::SearchContentMode::TextRegex: return "regex";
    }
    return "disabled";
}

constexpr size_t kMaxSearchHistoryItems = 10u;

[[nodiscard]] std::wstring StripSearchSingleLineControlCharacters(std::wstring_view text)
{
    std::wstring sanitized;
    sanitized.reserve(text.size());
    for (const wchar_t ch : text)
    {
        if (std::iswcntrl(static_cast<wint_t>(ch)) == 0)
        {
            sanitized.push_back(ch);
        }
    }
    return sanitized;
}

void SanitizeSearchHistory(std::vector<std::wstring>& history)
{
    std::vector<std::wstring> sanitized;
    sanitized.reserve(std::min(history.size(), kMaxSearchHistoryItems));
    for (const std::wstring& rawEntry : history)
    {
        std::wstring entry = StripSearchSingleLineControlCharacters(rawEntry);
        if (entry.empty())
        {
            continue;
        }

        const bool duplicate = std::any_of(
            sanitized.begin(), sanitized.end(), [&](const std::wstring& existing) noexcept { return OrdinalString::EqualsNoCase(existing, entry); });
        if (duplicate)
        {
            continue;
        }

        sanitized.push_back(std::move(entry));
        if (sanitized.size() >= kMaxSearchHistoryItems)
        {
            break;
        }
    }

    history = std::move(sanitized);
}

void SanitizeSearchDialogSettings(Common::Settings::SearchDialogSettings& settings)
{
    SanitizeSearchHistory(settings.recentRoots);
    SanitizeSearchHistory(settings.recentNamePatterns);
    SanitizeSearchHistory(settings.recentContentPatterns);

    settings.lastRoot           = StripSearchSingleLineControlCharacters(settings.lastRoot);
    settings.lastNamePattern    = StripSearchSingleLineControlCharacters(settings.lastNamePattern);
    settings.lastContentPattern = StripSearchSingleLineControlCharacters(settings.lastContentPattern);
}

void ParseSearchSettings(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* search = yyjson_obj_get(root, "search");
    if (! search || ! yyjson_is_obj(search))
    {
        return;
    }

    Common::Settings::SearchDialogSettings settings;

    auto parseHistory = [&](const char* key, std::vector<std::wstring>& dest)
    {
        yyjson_val* arr = yyjson_obj_get(search, key);
        if (! arr || ! yyjson_is_arr(arr))
        {
            return;
        }

        const size_t count = yyjson_arr_size(arr);
        dest.reserve(std::min(count, kMaxSearchHistoryItems));
        for (size_t i = 0; i < count && dest.size() < kMaxSearchHistoryItems; ++i)
        {
            yyjson_val* value = yyjson_arr_get(arr, i);
            if (! value || ! yyjson_is_str(value))
            {
                continue;
            }

            const char* utf8 = yyjson_get_str(value);
            if (! utf8)
            {
                continue;
            }

            std::wstring text = Utf16FromUtf8(utf8);
            text              = StripSearchSingleLineControlCharacters(text);
            if (text.empty())
            {
                continue;
            }

            const bool duplicate =
                std::any_of(dest.begin(), dest.end(), [&](const std::wstring& existing) noexcept { return OrdinalString::EqualsNoCase(existing, text); });
            if (! duplicate)
            {
                dest.push_back(std::move(text));
            }
        }
    };

    parseHistory("recentRoots", settings.recentRoots);
    parseHistory("recentNamePatterns", settings.recentNamePatterns);
    parseHistory("recentContentPatterns", settings.recentContentPatterns);

    if (const auto lastRoot = GetString(search, "lastRoot"))
    {
        settings.lastRoot = StripSearchSingleLineControlCharacters(Utf16FromUtf8(lastRoot.value()));
    }
    if (const auto lastNamePattern = GetString(search, "lastNamePattern"))
    {
        settings.lastNamePattern = StripSearchSingleLineControlCharacters(Utf16FromUtf8(lastNamePattern.value()));
    }
    if (const auto lastContentPattern = GetString(search, "lastContentPattern"))
    {
        settings.lastContentPattern = StripSearchSingleLineControlCharacters(Utf16FromUtf8(lastContentPattern.value()));
    }

    GetBool(search, "recursive", settings.recursive);
    GetBool(search, "includeFiles", settings.includeFiles);
    GetBool(search, "includeDirectories", settings.includeDirectories);
    GetBool(search, "followSymlinks", settings.followSymlinks);
    GetBool(search, "matchCaseName", settings.matchCaseName);
    GetBool(search, "matchCaseContent", settings.matchCaseContent);
    GetBool(search, "preferIndex", settings.preferIndex);
    GetBool(search, "wantSnippets", settings.wantSnippets);

    if (const auto nameMode = GetString(search, "nameMode"))
    {
        settings.nameMode = ParseSearchNameMode(nameMode.value());
    }
    if (const auto contentMode = GetString(search, "contentMode"))
    {
        settings.contentMode = ParseSearchContentMode(contentMode.value());
    }

    if (yyjson_val* maxResults = yyjson_obj_get(search, "maxResults"); maxResults && yyjson_is_uint(maxResults))
    {
        settings.maxResults = static_cast<uint64_t>(yyjson_get_uint(maxResults));
    }
    if (const auto sortColumnId = GetString(search, "sortColumnId"); sortColumnId.has_value())
    {
        settings.sortColumnId = Utf16FromUtf8(sortColumnId.value());
    }
    GetBool(search, "sortDescending", settings.sortDescending);

    ParseGridColumnLayout(search, "resultsGridLayout", settings.resultsGridLayout, [](std::string_view columnId) noexcept { return Utf16FromUtf8(columnId); });

    SanitizeSearchDialogSettings(settings);

    const Common::Settings::SearchDialogSettings defaults{};
    const bool hasNonDefault = ! settings.recentRoots.empty() || ! settings.recentNamePatterns.empty() || ! settings.recentContentPatterns.empty() ||
                               ! settings.lastRoot.empty() || ! settings.lastNamePattern.empty() || ! settings.lastContentPattern.empty() ||
                               settings.recursive != defaults.recursive || settings.includeFiles != defaults.includeFiles ||
                               settings.includeDirectories != defaults.includeDirectories || settings.followSymlinks != defaults.followSymlinks ||
                               settings.matchCaseName != defaults.matchCaseName || settings.matchCaseContent != defaults.matchCaseContent ||
                               settings.preferIndex != defaults.preferIndex || settings.wantSnippets != defaults.wantSnippets ||
                               settings.nameMode != defaults.nameMode || settings.contentMode != defaults.contentMode ||
                               settings.maxResults != defaults.maxResults || ! settings.sortColumnId.empty() ||
                               settings.sortDescending != defaults.sortDescending || ! settings.resultsGridLayout.empty();
    if (hasNonDefault)
    {
        out.search = std::move(settings);
    }
}

Common::Settings::BatchRenameCaseStyle ParseBatchRenameCaseStyle(std::string_view style) noexcept
{
    if (style == "lower")
    {
        return Common::Settings::BatchRenameCaseStyle::Lower;
    }
    if (style == "upper")
    {
        return Common::Settings::BatchRenameCaseStyle::Upper;
    }
    if (style == "mixed")
    {
        return Common::Settings::BatchRenameCaseStyle::Mixed;
    }
    return Common::Settings::BatchRenameCaseStyle::None;
}

const char* BatchRenameCaseStyleToString(Common::Settings::BatchRenameCaseStyle style) noexcept
{
    switch (style)
    {
        case Common::Settings::BatchRenameCaseStyle::None: return "none";
        case Common::Settings::BatchRenameCaseStyle::Lower: return "lower";
        case Common::Settings::BatchRenameCaseStyle::Upper: return "upper";
        case Common::Settings::BatchRenameCaseStyle::Mixed: return "mixed";
    }
    return "none";
}

constexpr size_t kMaxBatchRenameHistoryItems = 10u;

void SanitizeBatchRenameHistory(std::vector<std::wstring>& history)
{
    std::vector<std::wstring> sanitized;
    sanitized.reserve(std::min(history.size(), kMaxBatchRenameHistoryItems));
    for (const std::wstring& rawEntry : history)
    {
        std::wstring entry = StripSearchSingleLineControlCharacters(rawEntry);
        if (entry.empty())
        {
            continue;
        }

        const bool duplicate = std::any_of(
            sanitized.begin(), sanitized.end(), [&](const std::wstring& existing) noexcept { return OrdinalString::EqualsNoCase(existing, entry); });
        if (duplicate)
        {
            continue;
        }

        sanitized.push_back(std::move(entry));
        if (sanitized.size() >= kMaxBatchRenameHistoryItems)
        {
            break;
        }
    }

    history = std::move(sanitized);
}

void SanitizeBatchRenameSettings(Common::Settings::BatchRenameSettings& settings)
{
    SanitizeBatchRenameHistory(settings.recentMasks);
    SanitizeBatchRenameHistory(settings.recentNameTemplates);
    SanitizeBatchRenameHistory(settings.recentSearchPatterns);
    SanitizeBatchRenameHistory(settings.recentReplacePatterns);

    settings.lastRoot            = StripSearchSingleLineControlCharacters(settings.lastRoot);
    settings.flattenSeparator    = StripSearchSingleLineControlCharacters(settings.flattenSeparator);
    settings.previewSortColumnId = StripSearchSingleLineControlCharacters(settings.previewSortColumnId);
    if (settings.flattenSeparator.empty())
    {
        settings.flattenSeparator = Common::Settings::BatchRenameSettings{}.flattenSeparator;
    }
}

void ParseBatchRenameSettings(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* batchRename = yyjson_obj_get(root, "batchRename");
    if (! batchRename || ! yyjson_is_obj(batchRename))
    {
        return;
    }

    Common::Settings::BatchRenameSettings settings;

    auto parseHistory = [&](const char* key, std::vector<std::wstring>& dest)
    {
        yyjson_val* arr = yyjson_obj_get(batchRename, key);
        if (! arr || ! yyjson_is_arr(arr))
        {
            return;
        }

        const size_t count = yyjson_arr_size(arr);
        dest.reserve(std::min(count, kMaxBatchRenameHistoryItems));
        for (size_t i = 0; i < count && dest.size() < kMaxBatchRenameHistoryItems; ++i)
        {
            yyjson_val* value = yyjson_arr_get(arr, i);
            if (! value || ! yyjson_is_str(value))
            {
                continue;
            }

            const char* utf8 = yyjson_get_str(value);
            if (! utf8)
            {
                continue;
            }

            std::wstring text = StripSearchSingleLineControlCharacters(Utf16FromUtf8(utf8));
            if (text.empty())
            {
                continue;
            }

            const bool duplicate =
                std::any_of(dest.begin(), dest.end(), [&](const std::wstring& existing) noexcept { return OrdinalString::EqualsNoCase(existing, text); });
            if (! duplicate)
            {
                dest.push_back(std::move(text));
            }
        }
    };

    parseHistory("recentMasks", settings.recentMasks);
    parseHistory("recentNameTemplates", settings.recentNameTemplates);
    parseHistory("recentSearchPatterns", settings.recentSearchPatterns);
    parseHistory("recentReplacePatterns", settings.recentReplacePatterns);

    if (const auto lastRoot = GetString(batchRename, "lastRoot"))
    {
        settings.lastRoot = StripSearchSingleLineControlCharacters(Utf16FromUtf8(lastRoot.value()));
    }
    GetBool(batchRename, "includeSubdirectories", settings.includeSubdirectories);
    GetBool(batchRename, "includeFiles", settings.includeFiles);
    GetBool(batchRename, "includeFolders", settings.includeFolders);
    GetBool(batchRename, "regexEnabled", settings.regexEnabled);
    GetBool(batchRename, "caseSensitive", settings.caseSensitive);
    GetBool(batchRename, "wholeWords", settings.wholeWords);
    GetBool(batchRename, "replaceOnce", settings.replaceOnce);
    GetBool(batchRename, "excludeExtension", settings.excludeExtension);

    if (const auto flattenSeparator = GetString(batchRename, "flattenSeparator"))
    {
        settings.flattenSeparator = StripSearchSingleLineControlCharacters(Utf16FromUtf8(flattenSeparator.value()));
    }
    if (const auto fileNameCaseStyle = GetString(batchRename, "fileNameCaseStyle"))
    {
        settings.fileNameCaseStyle = ParseBatchRenameCaseStyle(fileNameCaseStyle.value());
    }
    if (const auto extensionCaseStyle = GetString(batchRename, "extensionCaseStyle"))
    {
        settings.extensionCaseStyle = ParseBatchRenameCaseStyle(extensionCaseStyle.value());
    }
    if (const auto previewSortColumnId = GetString(batchRename, "previewSortColumnId"))
    {
        settings.previewSortColumnId = StripSearchSingleLineControlCharacters(Utf16FromUtf8(previewSortColumnId.value()));
    }
    GetBool(batchRename, "previewSortDescending", settings.previewSortDescending);

    ParseGridColumnLayout(batchRename, "previewGridLayout", settings.previewGridLayout, [](std::string_view columnId) noexcept {
        return StripSearchSingleLineControlCharacters(Utf16FromUtf8(columnId));
    });

    SanitizeBatchRenameSettings(settings);

    const Common::Settings::BatchRenameSettings defaults{};
    const bool hasNonDefault = ! settings.lastRoot.empty() || ! settings.recentMasks.empty() || ! settings.recentNameTemplates.empty() ||
                               ! settings.recentSearchPatterns.empty() || ! settings.recentReplacePatterns.empty() ||
                               settings.includeSubdirectories != defaults.includeSubdirectories || settings.includeFiles != defaults.includeFiles ||
                               settings.includeFolders != defaults.includeFolders || settings.regexEnabled != defaults.regexEnabled ||
                               settings.caseSensitive != defaults.caseSensitive || settings.wholeWords != defaults.wholeWords ||
                               settings.replaceOnce != defaults.replaceOnce || settings.excludeExtension != defaults.excludeExtension ||
                               settings.flattenSeparator != defaults.flattenSeparator || settings.fileNameCaseStyle != defaults.fileNameCaseStyle ||
                               settings.extensionCaseStyle != defaults.extensionCaseStyle || ! settings.previewSortColumnId.empty() ||
                               settings.previewSortDescending != defaults.previewSortDescending || ! settings.previewGridLayout.empty();
    if (hasNonDefault)
    {
        out.batchRename = std::move(settings);
    }
}

HRESULT ParseShortcuts(yyjson_val* root, Common::Settings::Settings& out) noexcept
{
    yyjson_val* shortcuts = yyjson_obj_get(root, "shortcuts");
    if (! shortcuts)
    {
        return S_OK;
    }
    if (! yyjson_is_obj(shortcuts))
    {
        Debug::Error(L"Expected object value for key 'shortcuts'");
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    Common::Settings::ShortcutsSettings settings;
    const bool isSchemaV5OrLater = out.schemaVersion >= 5;
    GetUInt32(shortcuts, "migrationVersion", settings.migrationVersion);

    auto parseBindings = [&](const char* name, std::vector<Common::Settings::ShortcutBinding>& dest) noexcept -> HRESULT
    {
        const std::wstring scopeName = Utf16FromUtf8(name);
        yyjson_val* arr              = yyjson_obj_get(shortcuts, name);
        if (! arr)
        {
            return S_OK;
        }
        if (! yyjson_is_arr(arr))
        {
            Debug::Error(L"Expected array value for shortcuts key '{}'", scopeName.c_str());
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        const size_t count = yyjson_arr_size(arr);
        dest.reserve(count);

        for (size_t i = 0; i < count; ++i)
        {
            yyjson_val* binding = yyjson_arr_get(arr, i);
            if (! binding || ! yyjson_is_obj(binding))
            {
                Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected object", scopeName.c_str(), i);
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }

            uint32_t vk                               = 0;
            uint32_t modifiers                        = 0;
            Common::Keyboard::KeyPosition keyPosition = Common::Keyboard::KeyPosition::None;
            const auto commandIdText                  = GetString(binding, "commandId");

            yyjson_val* const vkVal          = yyjson_obj_get(binding, "vk");
            yyjson_val* const keyPositionVal = yyjson_obj_get(binding, "keyPosition");
            if (! commandIdText.has_value())
            {
                Debug::Error(L"Invalid shortcuts binding at '{}[{}]': missing required 'commandId'", scopeName.c_str(), i);
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }

            if (isSchemaV5OrLater)
            {
                if ((vkVal == nullptr) == (keyPositionVal == nullptr))
                {
                    Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected exactly one of 'vk' or 'keyPosition'", scopeName.c_str(), i);
                    return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                }

                if (vkVal && ! yyjson_is_str(vkVal))
                {
                    Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected string 'vk'", scopeName.c_str(), i);
                    return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                }
                if (keyPositionVal && ! yyjson_is_str(keyPositionVal))
                {
                    Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected string 'keyPosition'", scopeName.c_str(), i);
                    return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                }

                if (yyjson_obj_get(binding, "modifiers"))
                {
                    Debug::Error(L"Invalid shortcuts binding at '{}[{}]': unexpected legacy 'modifiers' field", scopeName.c_str(), i);
                    return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                }

                if (vkVal)
                {
                    const char* const vkText = yyjson_get_str(vkVal);
                    if (! vkText || ! TryParseVkFromText(std::string_view(vkText), vk))
                    {
                        Debug::Error(L"Invalid shortcuts binding at '{}[{}]': unsupported 'vk' value", scopeName.c_str(), i);
                        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                    }
                }
                else
                {
                    const char* const keyPositionText = yyjson_get_str(keyPositionVal);
                    keyPosition = keyPositionText ? Common::Keyboard::PositionFromToken(keyPositionText) : Common::Keyboard::KeyPosition::None;
                    if (keyPosition == Common::Keyboard::KeyPosition::None)
                    {
                        Debug::Error(L"Invalid shortcuts binding at '{}[{}]': unsupported 'keyPosition' value", scopeName.c_str(), i);
                        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                    }
                }

                if (yyjson_val* ctrlVal = yyjson_obj_get(binding, "ctrl"))
                {
                    if (! yyjson_is_bool(ctrlVal))
                    {
                        Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected boolean 'ctrl'", scopeName.c_str(), i);
                        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                    }
                    if (yyjson_get_bool(ctrlVal))
                    {
                        modifiers |= 1u;
                    }
                }

                if (yyjson_val* altVal = yyjson_obj_get(binding, "alt"))
                {
                    if (! yyjson_is_bool(altVal))
                    {
                        Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected boolean 'alt'", scopeName.c_str(), i);
                        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                    }
                    if (yyjson_get_bool(altVal))
                    {
                        modifiers |= 2u;
                    }
                }

                if (yyjson_val* shiftVal = yyjson_obj_get(binding, "shift"))
                {
                    if (! yyjson_is_bool(shiftVal))
                    {
                        Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected boolean 'shift'", scopeName.c_str(), i);
                        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                    }
                    if (yyjson_get_bool(shiftVal))
                    {
                        modifiers |= 4u;
                    }
                }
            }
            else
            {
                if (! vkVal || ! yyjson_is_uint(vkVal) || keyPositionVal)
                {
                    Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected integer 'vk'", scopeName.c_str(), i);
                    return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                }

                vk = static_cast<uint32_t>(yyjson_get_uint(vkVal));

                if (! GetUInt32(binding, "modifiers", modifiers))
                {
                    Debug::Error(L"Invalid shortcuts binding at '{}[{}]': expected integer 'modifiers'", scopeName.c_str(), i);
                    return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                }
            }

            if (vk > 0xFFu || modifiers > 7u)
            {
                Debug::Error(L"Invalid shortcuts binding at '{}[{}]': out-of-range 'vk' or 'modifiers'", scopeName.c_str(), i);
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }

            const std::wstring commandId = Utf16FromUtf8(commandIdText.value());
            if (commandId.empty() || commandId.rfind(L"cmd/", 0) != 0)
            {
                Debug::Error(L"Invalid shortcuts binding at '{}[{}]': unsupported 'commandId'", scopeName.c_str(), i);
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }
            const bool terminalScope = std::string_view(name) == "terminal";
            if (commandId == L"cmd/shortcut/passthrough" && ! terminalScope)
            {
                Debug::Error(L"Invalid shortcuts binding at '{}[{}]': pass-through is Terminal-only", scopeName.c_str(), i);
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }
            if (keyPosition != Common::Keyboard::KeyPosition::None && std::string_view(name) == "functionBar")
            {
                Debug::Error(L"Invalid shortcuts binding at '{}[{}]': physical key positions are not dispatchable in Function Bar scope", scopeName.c_str(), i);
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }

            Common::Settings::ShortcutBinding entry;
            entry.vk          = vk;
            entry.modifiers   = modifiers;
            entry.commandId   = commandId;
            entry.keyPosition = keyPosition;
            dest.push_back(std::move(entry));
        }

        return S_OK;
    };

    HRESULT hr = parseBindings("application", settings.application);
    if (FAILED(hr))
    {
        return hr;
    }

    hr = parseBindings("functionBar", settings.functionBar);
    if (FAILED(hr))
    {
        return hr;
    }

    hr = parseBindings("folderView", settings.folderView);
    if (FAILED(hr))
    {
        return hr;
    }

    hr = parseBindings("terminal", settings.terminal);
    if (FAILED(hr))
    {
        return hr;
    }

    GetBool(shortcuts, "applicationCollapsed", settings.applicationCollapsed);
    GetBool(shortcuts, "functionBarCollapsed", settings.functionBarCollapsed);
    GetBool(shortcuts, "folderViewCollapsed", settings.folderViewCollapsed);
    GetBool(shortcuts, "terminalCollapsed", settings.terminalCollapsed);
    if (const auto sortColumnId = GetString(shortcuts, "sortColumnId"); sortColumnId.has_value())
    {
        settings.sortColumnId = Utf16FromUtf8(sortColumnId.value());
    }
    GetBool(shortcuts, "sortDescending", settings.sortDescending);

    ParseGridColumnLayout(shortcuts, "gridLayout", settings.gridLayout, [](std::string_view columnId) noexcept { return Utf16FromUtf8(columnId); });

    out.shortcuts = std::move(settings);
    return S_OK;
}

[[nodiscard]] bool IsValidTerminalPersistenceText(std::wstring_view text, size_t maximumLength) noexcept
{
    return ! text.empty() && text.size() <= maximumLength && std::ranges::none_of(text, [](wchar_t value) noexcept { return value == L'\0' || value < L' '; });
}

HRESULT ParseTerminalSettings(yyjson_val* root, Common::Settings::Settings& out) noexcept
{
    yyjson_val* terminal = yyjson_obj_get(root, "terminal");
    if (terminal == nullptr)
    {
        return S_OK;
    }
    if (! yyjson_is_obj(terminal))
    {
        Debug::Error(L"Expected object value for key 'terminal'");
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    Common::Settings::TerminalSettings settings{};
    yyjson_val* floating = yyjson_obj_get(terminal, "floatingWindow");
    if (floating == nullptr)
    {
        out.terminal = std::move(settings);
        return S_OK;
    }
    if (! yyjson_is_obj(floating))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    Common::Settings::FloatingTerminalWindowSettings window{};
    if (! TryParseWindowPlacement(yyjson_obj_get(floating, "placement"), window.placement, true) ||
        ! GetBool(floating, "wasOpenAtCleanShutdown", window.wasOpenAtCleanShutdown))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    if (const auto activeTabId = GetString(floating, "activeTabId"); activeTabId.has_value())
    {
        window.activeTabId = Utf16FromUtf8(activeTabId.value());
        if (! window.activeTabId.empty() && ! IsValidTerminalPersistenceText(window.activeTabId, 128u))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
    }

    yyjson_val* tabs = yyjson_obj_get(floating, "tabs");
    if (tabs == nullptr || ! yyjson_is_arr(tabs))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    const size_t tabCount = yyjson_arr_size(tabs);
    window.tabs.reserve(tabCount);
    std::unordered_set<std::wstring> tabIds;
    tabIds.reserve(tabCount);
    for (size_t index = 0u; index < tabCount; ++index)
    {
        yyjson_val* item = yyjson_arr_get(tabs, index);
        if (item == nullptr || ! yyjson_is_obj(item))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
        const auto tabId         = GetString(item, "tabId");
        const auto profileId     = GetString(item, "profileId");
        const auto providerId    = GetString(item, "providerId");
        const auto canonicalPath = GetString(item, "canonicalPath");
        if (! tabId.has_value() || ! profileId.has_value() || ! providerId.has_value() || ! canonicalPath.has_value())
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        Common::Settings::FloatingTerminalTabSettings tab{};
        tab.tabId         = Utf16FromUtf8(tabId.value());
        tab.profileId     = Utf16FromUtf8(profileId.value());
        tab.providerId    = Utf16FromUtf8(providerId.value());
        tab.canonicalPath = Utf16FromUtf8(canonicalPath.value());
        if (! IsValidTerminalPersistenceText(tab.tabId, 128u) || ! IsValidTerminalPersistenceText(tab.profileId, 256u) ||
            ! IsValidTerminalPersistenceText(tab.providerId, 256u) || ! IsValidTerminalPersistenceText(tab.canonicalPath, 32'767u) ||
            ! tabIds.emplace(tab.tabId).second)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
        window.tabs.push_back(std::move(tab));
    }
    if (! window.activeTabId.empty() && ! tabIds.contains(window.activeTabId))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    if (window.activeTabId.empty() && ! window.tabs.empty())
    {
        window.activeTabId = window.tabs.front().tabId;
    }

    settings.floatingWindow = std::move(window);
    out.terminal            = std::move(settings);
    return S_OK;
}

void ParseCache(yyjson_val* root, Common::Settings::Settings& out)
{
    yyjson_val* cache = yyjson_obj_get(root, "cache");
    if (! cache || ! yyjson_is_obj(cache))
    {
        return;
    }

    Common::Settings::CacheSettings settings;

    yyjson_val* directoryInfo = GetObj(cache, "directoryInfo");
    if (directoryInfo)
    {
        uint64_t maxBytes = 0;
        if (GetDirectoryCacheBytes(directoryInfo, "maxBytes", maxBytes) && maxBytes > 0)
        {
            settings.directoryInfo.maxBytes = maxBytes;
        }

        uint32_t maxWatchers = 0;
        if (GetUInt32(directoryInfo, "maxWatchers", maxWatchers))
        {
            settings.directoryInfo.maxWatchers = maxWatchers;
        }

        uint32_t mruWatched = 0;
        if (GetUInt32(directoryInfo, "mruWatched", mruWatched))
        {
            settings.directoryInfo.mruWatched = mruWatched;
        }
    }

    out.cache = std::move(settings);
}

[[nodiscard]] HRESULT Utf8ForSettings(std::wstring_view value, std::string& out) noexcept
{
    const std::optional<std::string> utf8 = Common::Strings::TryUtf8FromUtf16Strict(value);
    if (! utf8.has_value())
    {
        out.clear();
        return HRESULT_FROM_WIN32(ERROR_NO_UNICODE_TRANSLATION);
    }
    out = utf8.value();
    return S_OK;
}

[[nodiscard]] HRESULT NewString(yyjson_mut_doc* doc, std::wstring_view value, yyjson_mut_val*& out) noexcept
{
    out = nullptr;
    std::string utf8;
    const HRESULT conversionHr = Utf8ForSettings(value, utf8);
    if (FAILED(conversionHr))
    {
        return conversionHr;
    }
    out = yyjson_mut_strncpy(doc, utf8.c_str(), utf8.size());
    return out ? S_OK : E_OUTOFMEMORY;
}

[[nodiscard]] HRESULT AddStringObjectMember(yyjson_mut_doc* doc, yyjson_mut_val* object, const char* key, const std::wstring& value) noexcept
{
    yyjson_mut_val* stringValue = nullptr;
    const HRESULT stringHr      = NewString(doc, value, stringValue);
    if (FAILED(stringHr))
    {
        return stringHr;
    }
    if (! yyjson_mut_obj_add_val(doc, object, key, stringValue))
    {
        return E_OUTOFMEMORY;
    }
    return S_OK;
}

[[nodiscard]] HRESULT NewWindowPlacementObject(yyjson_mut_doc* doc, const Common::Settings::WindowPlacement& placement, yyjson_mut_val*& out) noexcept
{
    out = yyjson_mut_obj(doc);
    if (! out)
    {
        return E_OUTOFMEMORY;
    }
    const char* stateText = placement.state == Common::Settings::WindowState::Maximized ? "maximized" : "normal";
    if (! yyjson_mut_obj_add_str(doc, out, "state", stateText))
    {
        return E_OUTOFMEMORY;
    }
    yyjson_mut_val* bounds = yyjson_mut_obj(doc);
    if (! bounds)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_int(doc, bounds, "x", placement.bounds.x) || ! yyjson_mut_obj_add_int(doc, bounds, "y", placement.bounds.y) ||
        ! yyjson_mut_obj_add_int(doc, bounds, "width", std::max(1, placement.bounds.width)) ||
        ! yyjson_mut_obj_add_int(doc, bounds, "height", std::max(1, placement.bounds.height)) || ! yyjson_mut_obj_add_val(doc, out, "bounds", bounds))
    {
        return E_OUTOFMEMORY;
    }
    if (placement.dpi.has_value() && ! yyjson_mut_obj_add_uint(doc, out, "dpi", placement.dpi.value()))
    {
        return E_OUTOFMEMORY;
    }
    if (! placement.monitorDeviceName.empty())
    {
        const HRESULT monitorHr = AddStringObjectMember(doc, out, "monitorDeviceName", placement.monitorDeviceName);
        if (FAILED(monitorHr))
        {
            return monitorHr;
        }
    }
    return S_OK;
}

[[nodiscard]] HRESULT AppendStringArrayValue(yyjson_mut_doc* doc, yyjson_mut_val* array, const std::wstring& value) noexcept
{
    yyjson_mut_val* stringValue = nullptr;
    const HRESULT stringHr      = NewString(doc, value, stringValue);
    if (FAILED(stringHr))
    {
        return stringHr;
    }
    if (! yyjson_mut_arr_add_val(array, stringValue))
    {
        return E_OUTOFMEMORY;
    }
    return S_OK;
}

[[nodiscard]] HRESULT AddStringArrayObjectMember(yyjson_mut_doc* doc, yyjson_mut_val* object, const char* key, const std::vector<std::wstring>& values) noexcept
{
    if (values.empty())
    {
        return S_OK;
    }

    yyjson_mut_val* array = yyjson_mut_arr(doc);
    if (! array)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, object, key, array))
    {
        return E_OUTOFMEMORY;
    }

    for (const std::wstring& value : values)
    {
        if (value.empty())
        {
            continue;
        }
        if (const HRESULT hr = AppendStringArrayValue(doc, array, value); FAILED(hr))
        {
            return hr;
        }
    }

    return S_OK;
}

[[nodiscard]] HRESULT AddFileActionMatchObject(yyjson_mut_doc* doc, yyjson_mut_val* array, const Common::Settings::FileActionMatch& match) noexcept
{
    yyjson_mut_val* matchObj = yyjson_mut_obj(doc);
    if (! matchObj)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_str(doc, matchObj, "kind", FileActionMatchKindToString(match.kind)))
    {
        return E_OUTOFMEMORY;
    }
    if (! match.value.empty())
    {
        if (const HRESULT hr = AddStringObjectMember(doc, matchObj, "value", match.value); FAILED(hr))
        {
            return hr;
        }
    }
    if (! yyjson_mut_arr_add_val(array, matchObj))
    {
        return E_OUTOFMEMORY;
    }
    return S_OK;
}

[[nodiscard]] HRESULT AddFileActionMatchesObjectMember(yyjson_mut_doc* doc,
                                                       yyjson_mut_val* object,
                                                       const char* key,
                                                       const std::vector<Common::Settings::FileActionMatch>& matches) noexcept
{
    if (matches.empty())
    {
        return S_OK;
    }

    yyjson_mut_val* arr = yyjson_mut_arr(doc);
    if (! arr)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, object, key, arr))
    {
        return E_OUTOFMEMORY;
    }

    for (const Common::Settings::FileActionMatch& match : matches)
    {
        if (const HRESULT hr = AddFileActionMatchObject(doc, arr, match); FAILED(hr))
        {
            return hr;
        }
    }

    return S_OK;
}

[[nodiscard]] HRESULT AddFileActionApplicabilityObjectMember(yyjson_mut_doc* doc,
                                                             yyjson_mut_val* actionObj,
                                                             const Common::Settings::FileActionDefinition& action) noexcept
{
    if (action.appliesTo.matches.empty() && action.appliesTo.computerNames.empty())
    {
        return S_OK;
    }

    yyjson_mut_val* appliesTo = yyjson_mut_obj(doc);
    if (! appliesTo)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, actionObj, "appliesTo", appliesTo))
    {
        return E_OUTOFMEMORY;
    }
    if (const HRESULT hr = AddFileActionMatchesObjectMember(doc, appliesTo, "matches", action.appliesTo.matches); FAILED(hr))
    {
        return hr;
    }
    if (const HRESULT hr = AddStringArrayObjectMember(doc, appliesTo, "computerNames", action.appliesTo.computerNames); FAILED(hr))
    {
        return hr;
    }
    return S_OK;
}

[[nodiscard]] HRESULT AddFileActionDefinitionsObjectMember(yyjson_mut_doc* doc,
                                                           yyjson_mut_val* section,
                                                           const std::vector<Common::Settings::FileActionDefinition>& definitions) noexcept
{
    if (definitions.empty())
    {
        return S_OK;
    }

    yyjson_mut_val* actions = yyjson_mut_arr(doc);
    if (! actions)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, section, "actions", actions))
    {
        return E_OUTOFMEMORY;
    }

    for (const Common::Settings::FileActionDefinition& action : definitions)
    {
        if (action.id.empty())
        {
            continue;
        }

        yyjson_mut_val* actionObj = yyjson_mut_obj(doc);
        if (! actionObj)
        {
            return E_OUTOFMEMORY;
        }

        if (const HRESULT hr = AddStringObjectMember(doc, actionObj, "id", action.id); FAILED(hr))
        {
            return hr;
        }
        if (! action.displayName.empty())
        {
            if (const HRESULT hr = AddStringObjectMember(doc, actionObj, "displayName", action.displayName); FAILED(hr))
            {
                return hr;
            }
        }
        if (! yyjson_mut_obj_add_str(doc, actionObj, "kind", FileActionKindToString(action.kind)))
        {
            return E_OUTOFMEMORY;
        }
        if (! action.enabled)
        {
            if (! yyjson_mut_obj_add_bool(doc, actionObj, "enabled", false))
            {
                return E_OUTOFMEMORY;
            }
        }
        if (! action.pluginId.empty())
        {
            if (const HRESULT hr = AddStringObjectMember(doc, actionObj, "pluginId", action.pluginId); FAILED(hr))
            {
                return hr;
            }
        }
        if (! action.executablePath.empty())
        {
            if (const HRESULT hr = AddStringObjectMember(doc, actionObj, "executablePath", action.executablePath); FAILED(hr))
            {
                return hr;
            }
        }
        if (! action.arguments.empty())
        {
            if (const HRESULT hr = AddStringObjectMember(doc, actionObj, "arguments", action.arguments); FAILED(hr))
            {
                return hr;
            }
        }
        if (! action.workingDirectory.empty())
        {
            if (const HRESULT hr = AddStringObjectMember(doc, actionObj, "workingDirectory", action.workingDirectory); FAILED(hr))
            {
                return hr;
            }
        }
        if (const HRESULT hr = AddFileActionApplicabilityObjectMember(doc, actionObj, action); FAILED(hr))
        {
            return hr;
        }

        if (! yyjson_mut_arr_add_val(actions, actionObj))
        {
            return E_OUTOFMEMORY;
        }
    }

    return S_OK;
}

[[nodiscard]] HRESULT AddAssociationRuleBase(yyjson_mut_doc* doc,
                                             yyjson_mut_val* ruleObj,
                                             const Common::Settings::FileActionMatch& match,
                                             const std::wstring& computerName) noexcept
{
    yyjson_mut_val* matchObj = yyjson_mut_obj(doc);
    if (! matchObj)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, ruleObj, "match", matchObj))
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_str(doc, matchObj, "kind", FileActionMatchKindToString(match.kind)))
    {
        return E_OUTOFMEMORY;
    }
    if (! match.value.empty())
    {
        if (const HRESULT hr = AddStringObjectMember(doc, matchObj, "value", match.value); FAILED(hr))
        {
            return hr;
        }
    }
    if (! computerName.empty())
    {
        if (const HRESULT hr = AddStringObjectMember(doc, ruleObj, "computerName", computerName); FAILED(hr))
        {
            return hr;
        }
    }
    return S_OK;
}

[[nodiscard]] HRESULT AddViewerAssociationsObjectMember(yyjson_mut_doc* doc,
                                                        yyjson_mut_val* section,
                                                        const std::vector<Common::Settings::ViewerAssociationRule>& associations) noexcept
{
    if (associations.empty())
    {
        return S_OK;
    }

    yyjson_mut_val* arr = yyjson_mut_arr(doc);
    if (! arr)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, section, "associations", arr))
    {
        return E_OUTOFMEMORY;
    }

    for (const Common::Settings::ViewerAssociationRule& rule : associations)
    {
        yyjson_mut_val* ruleObj = yyjson_mut_obj(doc);
        if (! ruleObj)
        {
            return E_OUTOFMEMORY;
        }
        if (const HRESULT hr = AddAssociationRuleBase(doc, ruleObj, rule.match, rule.computerName); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = AddStringObjectMember(doc, ruleObj, "viewActionId", rule.viewActionId); FAILED(hr))
        {
            return hr;
        }
        if (! rule.alternateViewActionId.empty())
        {
            if (const HRESULT hr = AddStringObjectMember(doc, ruleObj, "alternateViewActionId", rule.alternateViewActionId); FAILED(hr))
            {
                return hr;
            }
        }
        if (! yyjson_mut_arr_add_val(arr, ruleObj))
        {
            return E_OUTOFMEMORY;
        }
    }
    return S_OK;
}

[[nodiscard]] HRESULT AddEditorAssociationsObjectMember(yyjson_mut_doc* doc,
                                                        yyjson_mut_val* section,
                                                        const std::vector<Common::Settings::EditorAssociationRule>& associations) noexcept
{
    if (associations.empty())
    {
        return S_OK;
    }

    yyjson_mut_val* arr = yyjson_mut_arr(doc);
    if (! arr)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, section, "associations", arr))
    {
        return E_OUTOFMEMORY;
    }

    for (const Common::Settings::EditorAssociationRule& rule : associations)
    {
        yyjson_mut_val* ruleObj = yyjson_mut_obj(doc);
        if (! ruleObj)
        {
            return E_OUTOFMEMORY;
        }
        if (const HRESULT hr = AddAssociationRuleBase(doc, ruleObj, rule.match, rule.computerName); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = AddStringObjectMember(doc, ruleObj, "editActionId", rule.editActionId); FAILED(hr))
        {
            return hr;
        }
        if (! rule.alternateEditActionId.empty())
        {
            if (const HRESULT hr = AddStringObjectMember(doc, ruleObj, "alternateEditActionId", rule.alternateEditActionId); FAILED(hr))
            {
                return hr;
            }
        }
        if (! rule.editNewActionId.empty())
        {
            if (const HRESULT hr = AddStringObjectMember(doc, ruleObj, "editNewActionId", rule.editNewActionId); FAILED(hr))
            {
                return hr;
            }
        }
        if (! yyjson_mut_arr_add_val(arr, ruleObj))
        {
            return E_OUTOFMEMORY;
        }
    }
    return S_OK;
}

[[nodiscard]] HRESULT AddFileActionsObjectMember(yyjson_mut_doc* doc, yyjson_mut_val* root, const Common::Settings::FileActionsSettings& settings) noexcept
{
    const Common::Settings::FileActionsSettings defaults = Common::Settings::DefaultFileActionsSettings();
    if (settings == defaults)
    {
        return S_OK;
    }

    yyjson_mut_val* fileActions = yyjson_mut_obj(doc);
    if (! fileActions)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, root, "fileActions", fileActions))
    {
        return E_OUTOFMEMORY;
    }

    if (settings.viewers != Common::Settings::DefaultViewerFileActionsSettings())
    {
        yyjson_mut_val* viewers = yyjson_mut_obj(doc);
        if (! viewers)
        {
            return E_OUTOFMEMORY;
        }
        if (! yyjson_mut_obj_add_val(doc, fileActions, "viewers", viewers))
        {
            return E_OUTOFMEMORY;
        }
        if (const HRESULT hr = AddFileActionDefinitionsObjectMember(doc, viewers, settings.viewers.actions); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = AddViewerAssociationsObjectMember(doc, viewers, settings.viewers.associations); FAILED(hr))
        {
            return hr;
        }
    }

    if (settings.editors != Common::Settings::DefaultEditorFileActionsSettings())
    {
        yyjson_mut_val* editors = yyjson_mut_obj(doc);
        if (! editors)
        {
            return E_OUTOFMEMORY;
        }
        if (! yyjson_mut_obj_add_val(doc, fileActions, "editors", editors))
        {
            return E_OUTOFMEMORY;
        }
        if (const HRESULT hr = AddFileActionDefinitionsObjectMember(doc, editors, settings.editors.actions); FAILED(hr))
        {
            return hr;
        }
        if (const HRESULT hr = AddEditorAssociationsObjectMember(doc, editors, settings.editors.associations); FAILED(hr))
        {
            return hr;
        }
    }

    return S_OK;
}

[[nodiscard]] HRESULT AddUserMenuObjectMember(yyjson_mut_doc* doc, yyjson_mut_val* root, const Common::Settings::UserMenuSettings& settings) noexcept
{
    const Common::Settings::UserMenuSettings defaults{};
    if (settings == defaults)
    {
        return S_OK;
    }

    yyjson_mut_val* section = yyjson_mut_obj(doc);
    if (! section)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, root, "userMenu", section))
    {
        return E_OUTOFMEMORY;
    }
    return AddFileActionDefinitionsObjectMember(doc, section, settings.actions);
}

[[nodiscard]] HRESULT AddMakeFileListObjectMember(yyjson_mut_doc* doc, yyjson_mut_val* root, const Common::Settings::MakeFileListSettings& settings) noexcept
{
    const Common::Settings::MakeFileListSettings defaults{};
    if (settings == defaults)
    {
        return S_OK;
    }

    yyjson_mut_val* section = yyjson_mut_obj(doc);
    if (! section)
    {
        return E_OUTOFMEMORY;
    }
    if (! yyjson_mut_obj_add_val(doc, root, "makeFileList", section))
    {
        return E_OUTOFMEMORY;
    }

    if (settings.sourceMode != defaults.sourceMode && ! yyjson_mut_obj_add_str(doc, section, "sourceMode", MakeFileListSourceModeToString(settings.sourceMode)))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.recursive != defaults.recursive && ! yyjson_mut_obj_add_bool(doc, section, "recursive", settings.recursive))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.format != defaults.format && ! yyjson_mut_obj_add_str(doc, section, "format", MakeFileListFormatToString(settings.format)))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.outputTarget != defaults.outputTarget &&
        ! yyjson_mut_obj_add_str(doc, section, "outputTarget", MakeFileListOutputTargetToString(settings.outputTarget)))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.textMacro != defaults.textMacro)
    {
        if (const HRESULT hr = AddStringObjectMember(doc, section, "textMacro", settings.textMacro); FAILED(hr))
        {
            return hr;
        }
    }
    if (! settings.outputFile.empty())
    {
        if (const HRESULT hr = AddStringObjectMember(doc, section, "outputFile", settings.outputFile.wstring()); FAILED(hr))
        {
            return hr;
        }
    }
    if (settings.includeName != defaults.includeName && ! yyjson_mut_obj_add_bool(doc, section, "includeName", settings.includeName))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.includeFullPath != defaults.includeFullPath && ! yyjson_mut_obj_add_bool(doc, section, "includeFullPath", settings.includeFullPath))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.includeSize != defaults.includeSize && ! yyjson_mut_obj_add_bool(doc, section, "includeSize", settings.includeSize))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.includeModified != defaults.includeModified && ! yyjson_mut_obj_add_bool(doc, section, "includeModified", settings.includeModified))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.includeAttributes != defaults.includeAttributes && ! yyjson_mut_obj_add_bool(doc, section, "includeAttributes", settings.includeAttributes))
    {
        return E_OUTOFMEMORY;
    }
    if (settings.includeDirectories != defaults.includeDirectories &&
        ! yyjson_mut_obj_add_bool(doc, section, "includeDirectories", settings.includeDirectories))
    {
        return E_OUTOFMEMORY;
    }

    return S_OK;
}

} // namespace

namespace Common::Settings
{
HRESULT CreateConnectionProfileId(std::wstring& idOut) noexcept
{
    idOut.clear();

    GUID guid{};
    const HRESULT createHr = CoCreateGuid(&guid);
    if (FAILED(createHr))
    {
        return createHr;
    }

    std::array<wchar_t, 40u> text{};
    if (StringFromGUID2(guid, text.data(), static_cast<int>(text.size())) <= 0)
    {
        return E_FAIL;
    }

    return NormalizeConnectionProfileId(std::wstring_view(text.data() + 1u, 36u), idOut);
}

HRESULT NormalizeConnectionProfileId(std::wstring_view id, std::wstring& canonicalIdOut) noexcept
{
    canonicalIdOut.clear();
    if (id.size() != 36u)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    constexpr std::array<size_t, 4u> hyphenPositions{{8u, 13u, 18u, 23u}};
    canonicalIdOut.reserve(id.size());
    for (size_t index = 0u; index < id.size(); ++index)
    {
        const wchar_t ch            = id[index];
        const bool isHyphenPosition = std::ranges::find(hyphenPositions, index) != hyphenPositions.end();
        if (isHyphenPosition)
        {
            if (ch != L'-')
            {
                canonicalIdOut.clear();
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }
            canonicalIdOut.push_back(ch);
            continue;
        }

        if (ch >= L'0' && ch <= L'9')
        {
            canonicalIdOut.push_back(ch);
        }
        else if (ch >= L'a' && ch <= L'f')
        {
            canonicalIdOut.push_back(ch);
        }
        else if (ch >= L'A' && ch <= L'F')
        {
            canonicalIdOut.push_back(static_cast<wchar_t>(ch - L'A' + L'a'));
        }
        else
        {
            canonicalIdOut.clear();
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
    }

    return S_OK;
}

HRESULT ValidateConnectionProfileIds(const ConnectionsSettings& settings) noexcept
{
    std::unordered_set<std::wstring> usedIds;
    usedIds.reserve(settings.items.size());
    for (const auto& profile : settings.items)
    {
        if (profile.id == kQuickConnectConnectionId)
        {
            continue;
        }

        std::wstring canonicalId;
        if (FAILED(NormalizeConnectionProfileId(profile.id, canonicalId)) || canonicalId != profile.id || ! usedIds.insert(profile.id).second)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
    }
    return S_OK;
}

bool HasNonDefaultFileOperationsSettings(const FileOperationsSettings& fileOperations) noexcept
{
    const FileOperationsSettings defaults{};
    return fileOperations.autoDismissSuccess != defaults.autoDismissSuccess || fileOperations.showInformationalNotes != defaults.showInformationalNotes ||
           fileOperations.mirrorDecisionsInPane != defaults.mirrorDecisionsInPane || fileOperations.popupFooterOnly != defaults.popupFooterOnly ||
           fileOperations.popupCompactDensity != defaults.popupCompactDensity || fileOperations.popupThroughputExpanded != defaults.popupThroughputExpanded ||
           fileOperations.queueNewTasks != defaults.queueNewTasks || fileOperations.verifyAfterCopy != defaults.verifyAfterCopy ||
           fileOperations.copyLinkPolicy != defaults.copyLinkPolicy || fileOperations.maxParallelTransfers != defaults.maxParallelTransfers ||
           fileOperations.crossFsBridgeBufferSizeKB != defaults.crossFsBridgeBufferSizeKB ||
           fileOperations.defaultBandwidthLimitBytesPerSecond != defaults.defaultBandwidthLimitBytesPerSecond ||
           fileOperations.maxDiagnosticsLogFiles != defaults.maxDiagnosticsLogFiles ||
           fileOperations.diagnosticsInfoEnabled != defaults.diagnosticsInfoEnabled ||
           fileOperations.diagnosticsDebugEnabled != defaults.diagnosticsDebugEnabled || fileOperations.maxIssueReportFiles.has_value() ||
           fileOperations.maxDiagnosticsInMemory.has_value() || fileOperations.maxDiagnosticsPerFlush.has_value() ||
           fileOperations.diagnosticsFlushIntervalMs.has_value() || fileOperations.diagnosticsCleanupIntervalMs.has_value() ||
           ! fileOperations.issuesPaneSortColumnId.empty() || fileOperations.issuesPaneSortDescending != defaults.issuesPaneSortDescending ||
           ! fileOperations.issuesPaneGridLayout.empty() || ! fileOperations.verifiedSmbDeleteSourceRoots.empty();
}

bool HasNonDefaultConfirmationSettings(const ConfirmationSettings& confirmations) noexcept
{
    return confirmations != ConfirmationSettings{};
}

namespace
{
#ifdef ENABLE_TESTS
std::atomic<HANDLE> g_settingsRecoveryBackupEnteredEvent{nullptr};
std::atomic<HANDLE> g_settingsRecoveryBackupReleaseEvent{nullptr};

void MaybeStallSettingsRecoveryBeforeBackupForTest() noexcept
{
    const HANDLE enteredEvent = g_settingsRecoveryBackupEnteredEvent.load(std::memory_order_acquire);
    const HANDLE releaseEvent = g_settingsRecoveryBackupReleaseEvent.load(std::memory_order_acquire);
    if (enteredEvent)
    {
        static_cast<void>(SetEvent(enteredEvent));
    }
    if (releaseEvent)
    {
        static_cast<void>(WaitForSingleObject(releaseEvent, 15000u));
    }
}
#endif

[[nodiscard]] std::filesystem::path GetSettingsDirectoryPath() noexcept
{
#ifdef ENABLE_TESTS
    if (! GetEnvironmentString(kUnifiedTestRootEnvVar).empty())
    {
        // A configured test root is a trust boundary. Invalid or unauthorized
        // test configuration must fail closed instead of touching user settings.
        return GetUnifiedTestSettingsDirectoryPathFromEnvironment();
    }
#endif

    std::filesystem::path base;

    wil::unique_cotaskmem_string localAppData;
    const HRESULT hr = SHGetKnownFolderPath(FOLDERID_LocalAppData, 0, nullptr, localAppData.put());
    if (SUCCEEDED(hr) && localAppData)
    {
        base = std::filesystem::path(localAppData.get());
    }
    else
    {
        const DWORD required = GetEnvironmentVariableW(L"LOCALAPPDATA", nullptr, 0);
        if (required == 0)
        {
            return {};
        }

        std::wstring buffer(static_cast<size_t>(required), L'\0');
        const DWORD written = GetEnvironmentVariableW(L"LOCALAPPDATA", buffer.data(), required);
        if (written == 0 || written >= required)
        {
            return {};
        }

        buffer.resize(static_cast<size_t>(written));
        base = std::filesystem::path(buffer);
    }

    base /= kCompanyDirectoryName;
    base /= kSettingsDirectoryName;
    return base;
}

[[nodiscard]] std::wstring GetReleaseSettingsFileName(std::wstring_view appId)
{
    return std::format(L"{}.settings.json", appId);
}

[[nodiscard]] std::wstring GetVersionedSettingsFileName(std::wstring_view appId)
{
    return std::format(L"{}-{}.{}.settings.json", appId, VERSINFO_MAJOR, VERSINFO_MINOR);
}

#ifdef _DEBUG
[[nodiscard]] std::wstring GetDebugSettingsFileName(std::wstring_view appId)
{
    return std::format(L"{}-debug.settings.json", appId);
}
#endif

} // namespace

std::filesystem::path GetSettingsPath(std::wstring_view appId) noexcept
{
    if (appId.empty())
    {
        return {};
    }

    const std::filesystem::path base = GetSettingsDirectoryPath();
    if (base.empty())
    {
        return {};
    }

    // Preserve the legacy monitor profile for compatibility with older installations.
    if (appId == kLegacyMonitorSettingsAppId)
    {
        return base / L"RedSalamanderMonitor-7.0.settings.json";
    }

#ifdef _DEBUG
    return base / GetDebugSettingsFileName(appId);
#else
    return base / GetReleaseSettingsFileName(appId);
#endif
}

std::filesystem::path GetSettingsSchemaPath(std::wstring_view appId) noexcept
{
    if (appId.empty())
    {
        return {};
    }

    const std::filesystem::path settingsPath = GetSettingsPath(appId);
    if (settingsPath.empty())
    {
        return {};
    }

    std::wstring fileName(appId);
    fileName += L".settings.schema.json";
    return settingsPath.parent_path() / fileName;
}

std::string_view GetSettingsStoreSchemaJsonUtf8() noexcept
{
    static std::once_flag once;
    static std::string cached;

    std::call_once(once,
                   []
    {
        const std::filesystem::path schemaPath = GetShippedSettingsStoreSchemaPath();
        if (schemaPath.empty())
        {
            return;
        }

        const DWORD attrs = GetFileAttributesW(schemaPath.c_str());
        if (attrs == INVALID_FILE_ATTRIBUTES || (attrs & FILE_ATTRIBUTE_DIRECTORY) != 0)
        {
            Debug::Warning(L"Shipped settings schema file is missing: '{}'", schemaPath.c_str());
            return;
        }

        std::string bytes;
        const HRESULT hr = ReadFileBytes(schemaPath, bytes);
        if (FAILED(hr))
        {
            Debug::Warning(L"Failed to read shipped settings schema '{}': hr=0x{:08X}", schemaPath.c_str(), static_cast<unsigned long>(hr));
            return;
        }

        StripUtf8BomInPlace(bytes);
        cached = std::move(bytes);
    });

    return cached;
}

namespace
{
[[nodiscard]] HRESULT ResolveSettingsLoadPath(std::wstring_view appId, std::filesystem::path& outPath, bool* canonicalTarget = nullptr) noexcept
{
    if (canonicalTarget)
    {
        *canonicalTarget = true;
    }
    outPath = GetSettingsPath(appId);
    if (outPath.empty())
    {
        return E_FAIL;
    }
    if (! IsSettingsFileMissing(outPath))
    {
        return S_OK;
    }

#ifdef ENABLE_TESTS
    if (const auto afterMissingName = std::exchange(g_afterMissingSettingsNameForTest, nullptr))
    {
        afterMissingName(outPath);
    }
#endif

    // A two-move save leaves the canonical name vacant only while its record exists.
    // Live readers preserve the loaded profile instead of adopting a legacy fallback here.
    if (! IsSettingsFileMissing(SettingsSaveRecordPath(outPath)))
    {
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }
    // Publication may have filled the name and retired the record since the first probe.
    // Give that canonical file precedence over any compatibility profile.
    if (! IsSettingsFileMissing(outPath))
    {
        return S_OK;
    }

    const std::filesystem::path directory   = outPath.parent_path();
    const bool legacyMonitor                = appId == kLegacyMonitorSettingsAppId;
    const std::filesystem::path releasePath = directory / GetReleaseSettingsFileName(appId);
    std::filesystem::path fallback;
    if (legacyMonitor)
    {
        fallback = releasePath;
    }
    else
    {
#ifdef _DEBUG
        if (! IsSettingsFileMissing(releasePath))
        {
            fallback = releasePath;
        }
        else
#endif
        {
            fallback = directory / GetVersionedSettingsFileName(appId);
        }
    }

    if (IsSettingsFileMissing(fallback))
    {
        return S_FALSE;
    }
    outPath = std::move(fallback);
    if (canonicalTarget)
    {
        *canonicalTarget = false;
    }
    return S_OK;
}

void ResetSettingsLoadRecoveryInfo(SettingsLoadRecoveryInfo* recovery) noexcept
{
    if (recovery)
    {
        *recovery = SettingsLoadRecoveryInfo{};
    }
}

[[nodiscard]] bool IsKnownSettingsTopLevelMember(std::string_view key) noexcept
{
    static constexpr std::array<std::string_view, 26> kKnownMembers{{
        "$schema",  "schemaVersion",  "windows",   "theme",       "plugins",       "extensions",     "fileActions",
        "userMenu", "makeFileList",   "shortcuts", "terminal",    "cache",         "folders",        "monitor",
        "mainMenu", "startup",        "ui",        "mouse",       "connections",   "fileOperations", "compareDirectories",
        "hotPaths", "selectionMasks", "search",    "batchRename", "confirmations",
    }};
    return std::ranges::find(kKnownMembers, key) != kKnownMembers.end();
}

[[nodiscard]] HRESULT PreserveOpaqueTopLevelMember(yyjson_val* root, std::string_view key, Settings& settings) noexcept
{
    yyjson_val* value = yyjson_obj_getn(root, key.data(), key.size());
    if (! value)
    {
        return S_FALSE;
    }

    JsonValue copy;
    const HRESULT copyHr = ConvertYyjsonToJsonValue(value, copy);
    if (FAILED(copyHr))
    {
        return copyHr;
    }
    settings.persistence.opaqueTopLevelMembers.emplace_back(std::string(key), std::move(copy));
    return S_OK;
}

[[nodiscard]] HRESULT PreserveUnknownTopLevelMembers(yyjson_val* root, Settings& settings) noexcept
{
    yyjson_val* key      = nullptr;
    yyjson_obj_iter iter = yyjson_obj_iter_with(root);
    while ((key = yyjson_obj_iter_next(&iter)))
    {
        yyjson_val* value = yyjson_obj_iter_get_val(key);
        if (! value || ! yyjson_is_str(key))
        {
            continue;
        }

        const char* keyText = yyjson_get_str(key);
        if (! keyText)
        {
            continue;
        }
        const std::string_view keyView(keyText, yyjson_get_len(key));
        if (IsKnownSettingsTopLevelMember(keyView))
        {
            continue;
        }

        JsonValue copy;
        const HRESULT copyHr = ConvertYyjsonToJsonValue(value, copy);
        if (FAILED(copyHr))
        {
            return copyHr;
        }
        settings.persistence.opaqueTopLevelMembers.emplace_back(std::string(keyView), std::move(copy));
    }
    return S_OK;
}

void RecordSectionRecovery(SettingsLoadRecoveryInfo* recovery, SettingsLoadRecoveryReason reason, HRESULT hr)
{
    if (! recovery)
    {
        return;
    }
    if (recovery->reason == SettingsLoadRecoveryReason::None)
    {
        recovery->reason = reason;
        recovery->hr     = hr;
    }
    recovery->usedDefaults = true;
    recovery->sectionRecoveries.push_back(SettingsSectionRecoveryInfo{.reason = reason, .hr = hr});
}

[[nodiscard]] HRESULT RecoverSettingsLoadFailure(const std::filesystem::path& path,
                                                 Settings& out,
                                                 SettingsLoadRecoveryReason reason,
                                                 HRESULT hr,
                                                 bool backupBadFile,
                                                 bool fallbackToDefaults,
                                                 SettingsLoadRecoveryInfo* recovery,
                                                 const std::optional<SettingsFileStamp>& sourceStamp,
                                                 HANDLE diagnosedFile,
                                                 bool sourceExists,
                                                 int64_t unsupportedSchemaVersion = 0) noexcept
{
    if (recovery)
    {
        recovery->reason                   = reason;
        recovery->hr                       = hr;
        recovery->settingsPath             = path;
        recovery->unsupportedSchemaVersion = unsupportedSchemaVersion;
    }

    if (! fallbackToDefaults)
    {
        return hr;
    }

    out                               = Settings{};
    out.persistence.expectedFileStamp = sourceStamp;
    if (recovery)
    {
        recovery->usedDefaults = true;
    }

    bool sourcePreserved = sourceExists;
    if (backupBadFile && sourceStamp.has_value() && diagnosedFile != nullptr && diagnosedFile != INVALID_HANDLE_VALUE)
    {
#ifdef ENABLE_TESTS
        MaybeStallSettingsRecoveryBeforeBackupForTest();
#endif
        std::filesystem::path backupPath;
        const HRESULT backupHr = BackupSettingsFileGuarded(path, sourceStamp, diagnosedFile, backupPath);
        if (backupHr == S_OK)
        {
            sourcePreserved = false;
            out.persistence.expectedFileStamp.reset();
            if (recovery)
            {
                recovery->backupPath = backupPath;
                recovery->backedUp   = true;
            }
        }
        else if (backupHr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH))
        {
            if (! backupPath.empty() && recovery)
            {
                recovery->backupPath = backupPath;
                recovery->backedUp   = true;
            }
            out.persistence.savePermission = SettingsSavePermission::ExplicitReplacementRequired;
            if (recovery)
            {
                recovery->hr = backupHr;
            }
            return backupHr;
        }
    }
    if (sourcePreserved)
    {
        // Defaults derived from an unreadable/invalid source must never overwrite the only
        // recovery artifact. Explicit replacement first moves that source to a backup.
        out.persistence.savePermission = SettingsSavePermission::ExplicitReplacementRequired;
    }

    return S_FALSE;
}

[[nodiscard]] HRESULT LoadSettingsFromResolvedPath(const std::filesystem::path& path,
                                                   Settings& out,
                                                   bool backupBadFile,
                                                   bool fallbackToDefaults,
                                                   SettingsLoadRecoveryInfo* recovery,
                                                   SettingsCommitLock* readLock = nullptr) noexcept
{
    std::string bytes;
    std::optional<SettingsFileStamp> sourceStamp;
    wil::unique_hfile sourceFile;
    bool sourceExists    = false;
    const HRESULT readHr = ReadFileBytes(path, bytes, &sourceStamp, std::addressof(sourceFile), &sourceExists);
    if (readLock)
    {
        // Keep the read serialized with cooperative writers. Bad-file recovery takes its own lock.
        readLock->Release();
    }
    if (readHr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH))
    {
        return readHr;
    }
    if (FAILED(readHr))
    {
        return RecoverSettingsLoadFailure(
            path, out, SettingsLoadRecoveryReason::ReadFailed, readHr, false, fallbackToDefaults, recovery, sourceStamp, sourceFile.get(), sourceExists);
    }

    yyjson_read_err err{};
    yyjson_doc* doc = yyjson_read_opts(bytes.data(), bytes.size(), YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM, nullptr, &err);
    if (! doc)
    {
        LogJsonParseError(L"settings file", path, err);
        return RecoverSettingsLoadFailure(path,
                                          out,
                                          SettingsLoadRecoveryReason::InvalidJson,
                                          HRESULT_FROM_WIN32(ERROR_INVALID_DATA),
                                          backupBadFile,
                                          fallbackToDefaults,
                                          recovery,
                                          sourceStamp,
                                          sourceFile.get(),
                                          true);
    }

    auto freeDoc = wil::scope_exit([&] { yyjson_doc_free(doc); });

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        Debug::Error(L"Failed to parse settings file '{}': expected object at root", path.c_str());
        return RecoverSettingsLoadFailure(path,
                                          out,
                                          SettingsLoadRecoveryReason::InvalidRoot,
                                          HRESULT_FROM_WIN32(ERROR_INVALID_DATA),
                                          backupBadFile,
                                          fallbackToDefaults,
                                          recovery,
                                          sourceStamp,
                                          sourceFile.get(),
                                          true);
    }

    yyjson_val* schema = yyjson_obj_get(root, "schemaVersion");
    if (! schema || ! yyjson_is_int(schema))
    {
        Debug::Error(L"Unsupported schema version in settings file '{}'", path.c_str());
        return RecoverSettingsLoadFailure(path,
                                          out,
                                          SettingsLoadRecoveryReason::MissingSchemaVersion,
                                          HRESULT_FROM_WIN32(ERROR_INVALID_DATA),
                                          backupBadFile,
                                          fallbackToDefaults,
                                          recovery,
                                          sourceStamp,
                                          sourceFile.get(),
                                          true);
    }

    const int64_t schemaVersion = yyjson_get_int(schema);
    if (schemaVersion != 16)
    {
        Debug::Error(L"Unsupported schema version in settings file '{}'", path.c_str());
        if (schemaVersion > 16 && fallbackToDefaults)
        {
            out                                 = Settings{};
            out.persistence.expectedFileStamp   = sourceStamp;
            out.persistence.savePermission      = SettingsSavePermission::ExplicitReplacementRequired;
            out.persistence.sourceSchemaVersion = schemaVersion;
            if (recovery)
            {
                recovery->reason                   = SettingsLoadRecoveryReason::UnsupportedSchemaVersion;
                recovery->hr                       = HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
                recovery->settingsPath             = path;
                recovery->unsupportedSchemaVersion = schemaVersion;
                recovery->usedDefaults             = true;
            }
            return S_FALSE;
        }
        return RecoverSettingsLoadFailure(path,
                                          out,
                                          SettingsLoadRecoveryReason::UnsupportedSchemaVersion,
                                          HRESULT_FROM_WIN32(ERROR_INVALID_DATA),
                                          backupBadFile,
                                          fallbackToDefaults,
                                          recovery,
                                          sourceStamp,
                                          sourceFile.get(),
                                          true,
                                          schemaVersion);
    }

    Settings parsed{};
    parsed.schemaVersion                   = static_cast<uint32_t>(schemaVersion);
    parsed.persistence.expectedFileStamp   = sourceStamp;
    parsed.persistence.sourceSchemaVersion = schemaVersion;

    const HRESULT preserveUnknownHr = PreserveUnknownTopLevelMembers(root, parsed);
    if (FAILED(preserveUnknownHr))
    {
        return preserveUnknownHr;
    }

    yyjson_val* extensions = GetObj(root, "extensions");
    if (yyjson_obj_get(root, "viewers") || yyjson_obj_get(root, "editors") || (extensions && yyjson_obj_get(extensions, "openWithViewerByExtension")))
    {
        Debug::Error(L"Settings v16 contains legacy viewer/editor action shape in '{}'", path.c_str());
        return RecoverSettingsLoadFailure(path,
                                          out,
                                          SettingsLoadRecoveryReason::LegacyShape,
                                          HRESULT_FROM_WIN32(ERROR_INVALID_DATA),
                                          backupBadFile,
                                          fallbackToDefaults,
                                          recovery,
                                          sourceStamp,
                                          sourceFile.get(),
                                          true);
    }

    ParseWindows(root, parsed);
    ParseTheme(root, parsed);
    if (schemaVersion >= 2)
    {
        ParsePlugins(root, parsed);
    }
    ParseExtensions(root, parsed);
    bool recoveredSection       = false;
    const HRESULT fileActionsHr = ParseFileActions(root, parsed);
    if (FAILED(fileActionsHr))
    {
        parsed.fileActions       = DefaultFileActionsSettings();
        const HRESULT preserveHr = PreserveOpaqueTopLevelMember(root, "fileActions", parsed);
        if (FAILED(preserveHr))
        {
            return preserveHr;
        }
        recoveredSection = true;
        RecordSectionRecovery(recovery, SettingsLoadRecoveryReason::FileActionsInvalid, fileActionsHr);
    }
    const HRESULT userMenuHr = ParseUserMenuSettings(root, parsed.userMenu);
    if (FAILED(userMenuHr))
    {
        parsed.userMenu          = UserMenuSettings{};
        const HRESULT preserveHr = PreserveOpaqueTopLevelMember(root, "userMenu", parsed);
        if (FAILED(preserveHr))
        {
            return preserveHr;
        }
        recoveredSection = true;
        RecordSectionRecovery(recovery, SettingsLoadRecoveryReason::UserMenuInvalid, userMenuHr);
    }
    ParseMakeFileListSettings(root, parsed);
    const HRESULT shortcutsHr = ParseShortcuts(root, parsed);
    if (FAILED(shortcutsHr))
    {
        parsed.shortcuts.reset();
        const HRESULT preserveHr = PreserveOpaqueTopLevelMember(root, "shortcuts", parsed);
        if (FAILED(preserveHr))
        {
            return preserveHr;
        }
        recoveredSection = true;
        RecordSectionRecovery(recovery, SettingsLoadRecoveryReason::ShortcutsInvalid, shortcutsHr);
    }
    const HRESULT terminalHr = ParseTerminalSettings(root, parsed);
    if (FAILED(terminalHr))
    {
        parsed.terminal.reset();
        const HRESULT preserveHr = PreserveOpaqueTopLevelMember(root, "terminal", parsed);
        if (FAILED(preserveHr))
        {
            return preserveHr;
        }
        recoveredSection = true;
        RecordSectionRecovery(recovery, SettingsLoadRecoveryReason::TerminalInvalid, terminalHr);
    }
    ParseCache(root, parsed);
    ParseFolders(root, parsed);
    ParseMonitor(root, parsed);
    ParseMainMenu(root, parsed);
    ParseStartup(root, parsed);
    ParseUi(root, parsed);
    ParseMouse(root, parsed);
    const HRESULT connectionsHr = ParseConnections(root, parsed, fallbackToDefaults, recovery ? &recovery->connectionProfileIdMigrations : nullptr);
    if (FAILED(connectionsHr))
    {
        return connectionsHr;
    }
    if (connectionsHr == S_FALSE)
    {
        recoveredSection = true;
        RecordSectionRecovery(recovery, SettingsLoadRecoveryReason::ConnectionProfileIdsMigrated, S_FALSE);
    }
    ParseFileOperations(root, parsed);
    ParseConfirmations(root, parsed);
    ParseCompareDirectories(root, parsed);
    ParseHotPaths(root, parsed);
    ParseSelectionMasks(root, parsed);
    ParseSearchSettings(root, parsed);
    ParseBatchRenameSettings(root, parsed);

    parsed.schemaVersion = 16;
    out                  = std::move(parsed);
    if (recovery)
    {
        if (! recoveredSection)
        {
            recovery->hr = S_OK;
        }
        recovery->settingsPath = path;
    }
    return recoveredSection && fallbackToDefaults ? S_FALSE : S_OK;
}

[[nodiscard]] HRESULT TryGetSettingsFileStampForPath(const std::filesystem::path& path, SettingsFileStamp& out) noexcept
{
    out = SettingsFileStamp{};

    if (path.empty())
    {
        return E_INVALIDARG;
    }

    const std::wstring extendedPath = Common::Paths::ToExtendedWin32Path(path.native());
    constexpr DWORD openFlags       = FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS;
    wil::unique_handle file(CreateFileW(
        extendedPath.c_str(), FILE_READ_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, openFlags, nullptr));
    if (! file)
    {
        const DWORD lastError = GetLastError();
        if (lastError == ERROR_FILE_NOT_FOUND || lastError == ERROR_PATH_NOT_FOUND)
        {
            return S_FALSE;
        }

        const DWORD logged = Debug::ErrorWithLastError(L"Failed to open settings file stamp source '{}'", path.c_str());
        return HRESULT_FROM_WIN32(logged);
    }

    if (const HRESULT regularHr = RejectDirectoryOrReparsePoint(file.get()); FAILED(regularHr))
    {
        return regularHr;
    }

    const HRESULT stampHr = GetFileStampByHandle(file.get(), out);
    if (FAILED(stampHr))
    {
        Debug::Error(L"Failed to query settings file stamp for '{}' (hr=0x{:08X})", path.c_str(), static_cast<unsigned long>(stampHr));
        return stampHr;
    }
    return S_OK;
}

void PrepareLoadedSettingsForSaveTarget(std::wstring_view appId, const std::filesystem::path& loadedPath, Settings& settings) noexcept
{
    const std::filesystem::path saveTarget = GetSettingsPath(appId);
    if (saveTarget.empty() || Common::Paths::NormalizedWindowsPathEqualsNoCase(loadedPath.native(), saveTarget.native()))
    {
        return;
    }

    // Fallback profiles are import sources. Save against the observed absence of the canonical name.
    settings.persistence.expectedFileStamp.reset();
    settings.persistence.savePermission = SettingsSavePermission::Automatic;
}
} // namespace

#ifdef ENABLE_TESTS
void DebugSetSettingsRecoveryBackupStallForTest(HANDLE enteredEvent, HANDLE releaseEvent) noexcept
{
    g_settingsRecoveryBackupEnteredEvent.store(enteredEvent, std::memory_order_release);
    g_settingsRecoveryBackupReleaseEvent.store(releaseEvent, std::memory_order_release);
}

void DebugUseFixedSettingsBackupTimestampForTest(bool enabled) noexcept
{
    g_useFixedSettingsBackupTimestampForTest.store(enabled, std::memory_order_release);
}

void DebugSetSettingsGuardedPublishHookForTest(void (*hook)(const std::filesystem::path&) noexcept) noexcept
{
    Common::Files::Testing::g_beforeGuardedFilePublish = hook;
}

void DebugSetSettingsMissingNameHookForTest(void (*hook)(const std::filesystem::path&) noexcept) noexcept
{
    g_afterMissingSettingsNameForTest = hook;
}

void DebugFailNextSettingsRenameExForTest(HRESULT hr) noexcept
{
    Common::Files::Testing::FailNextLocalFileTransactionRenameEx(hr);
}

void DebugFailNextSettingsGuardedBackupDeleteForTest() noexcept
{
    Common::Files::Testing::FailNextGuardedBackupDelete();
}
#endif

HRESULT LoadSettings(std::wstring_view appId, Settings& out) noexcept
{
    return LoadSettingsWithRecoveryInfo(appId, out, nullptr);
}

HRESULT LoadSettingsWithRecoveryInfo(std::wstring_view appId, Settings& out, SettingsLoadRecoveryInfo* recovery) noexcept
{
    std::filesystem::path interruptedRetainedBackup;
    bool restoredInterruptedSave = false;

    const auto loadAttempt = [&]() noexcept -> HRESULT
    {
        ResetSettingsLoadRecoveryInfo(recovery);
        out = Settings{};

        auto canonical = GetSettingsPath(appId);
        if (canonical.empty())
        {
            return E_FAIL;
        }

        SettingsCommitLock readLock;
        const HRESULT lockHr = SettingsCommitLock::Acquire(canonical, readLock);
        // A cold reader can still read a healthy canonical file on a read-only directory.
        // An unresolved record blocks fallback and any attempt to back up the canonical file.
        std::filesystem::path attemptRetainedBackup;
        const HRESULT interruptedHr = SUCCEEDED(lockHr) ? RecoverInterruptedSettingsSave(canonical, recovery ? &attemptRetainedBackup : nullptr)
                                      : IsSettingsFileMissing(SettingsSaveRecordPath(canonical)) ? S_FALSE
                                                                                                 : lockHr;
        if (interruptedHr == S_OK)
        {
            restoredInterruptedSave = true;
        }
        if (! attemptRetainedBackup.empty())
        {
            interruptedRetainedBackup = std::move(attemptRetainedBackup);
        }
        if (FAILED(interruptedHr))
        {
            Debug::Warning(
                L"Could not recover interrupted settings save for '{}' (hr=0x{:08X}).", canonical.c_str(), static_cast<unsigned long>(interruptedHr));
            if (IsSettingsFileMissing(canonical))
            {
                if (recovery)
                {
                    recovery->hr                          = interruptedHr;
                    recovery->reason                      = SettingsLoadRecoveryReason::ReadFailed;
                    recovery->settingsPath                = std::move(canonical);
                    recovery->retainedBackupPath          = interruptedRetainedBackup;
                    recovery->restoredFromInterruptedSave = restoredInterruptedSave;
                }
                return interruptedHr;
            }
        }

        std::filesystem::path path;
        bool canonicalTarget    = false;
        const HRESULT resolveHr = ResolveSettingsLoadPath(appId, path, &canonicalTarget);
        if (resolveHr != S_OK)
        {
            if (recovery)
            {
                recovery->hr                          = resolveHr;
                recovery->settingsPath                = path;
                recovery->retainedBackupPath          = interruptedRetainedBackup;
                recovery->restoredFromInterruptedSave = restoredInterruptedSave;
                if (resolveHr == S_FALSE)
                {
                    recovery->reason       = SettingsLoadRecoveryReason::SettingsFileMissing;
                    recovery->usedDefaults = true;
                }
            }
            return resolveHr;
        }

        const HRESULT loadHr = LoadSettingsFromResolvedPath(path, out, canonicalTarget && SUCCEEDED(interruptedHr), true, recovery, &readLock);
        if (SUCCEEDED(loadHr))
        {
            PrepareLoadedSettingsForSaveTarget(appId, path, out);
        }
        if (recovery && loadHr != HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH))
        {
            if (recovery->retainedBackupPath.empty())
            {
                recovery->retainedBackupPath = interruptedRetainedBackup;
            }
            recovery->restoredFromInterruptedSave = recovery->restoredFromInterruptedSave || restoredInterruptedSave;
        }
        return loadHr;
    };

    const HRESULT loadHr = loadAttempt();
    // The file changed between reading and recovery. Resolve the current name once.
    return loadHr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) ? loadAttempt() : loadHr;
}

HRESULT TryLoadSettingsNoRecovery(std::wstring_view appId, Settings& out) noexcept
{
    out = Settings{};

    std::filesystem::path path;
    const HRESULT resolveHr = ResolveSettingsLoadPath(appId, path);
    if (resolveHr != S_OK)
    {
        return resolveHr;
    }

    const HRESULT loadHr = LoadSettingsFromResolvedPath(path, out, false, false, nullptr);
    if (SUCCEEDED(loadHr))
    {
        PrepareLoadedSettingsForSaveTarget(appId, path, out);
    }
    return loadHr;
}

HRESULT TryGetSettingsFileStamp(std::wstring_view appId, SettingsFileStamp& out) noexcept
{
    if (appId.empty())
    {
        out = SettingsFileStamp{};
        return E_INVALIDARG;
    }

    std::filesystem::path path;
    const HRESULT resolveHr = ResolveSettingsLoadPath(appId, path);
    if (resolveHr != S_OK)
    {
        out = SettingsFileStamp{};
        return resolveHr;
    }

    return TryGetSettingsFileStampForPath(path, out);
}

HRESULT BackupSettingsForExplicitReplacement(std::wstring_view appId,
                                             const std::optional<SettingsFileStamp>& expectedStamp,
                                             std::filesystem::path& backupPath) noexcept
{
    backupPath.clear();
    std::filesystem::path path;
    bool canonicalTarget    = false;
    const HRESULT resolveHr = ResolveSettingsLoadPath(appId, path, &canonicalTarget);
    if (resolveHr != S_OK)
    {
        if (resolveHr == S_FALSE && expectedStamp.has_value())
        {
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
        return resolveHr;
    }

    if (! canonicalTarget)
    {
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }

    const std::wstring extendedPath = Common::Paths::ToExtendedWin32Path(path.native());
    constexpr DWORD openFlags       = FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS;
    wil::unique_hfile diagnosedFile(
        CreateFileW(extendedPath.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, openFlags, nullptr));
    if (! diagnosedFile)
    {
        const DWORD error = GetLastError();
        return HRESULT_FROM_WIN32(error == ERROR_SUCCESS ? ERROR_OPEN_FAILED : error);
    }
    return BackupSettingsFileGuarded(path, expectedStamp, diagnosedFile.get(), backupPath);
}

std::wstring FormatColor(uint32_t argb)
{
    const uint8_t a = static_cast<uint8_t>((argb >> 24) & 0xFFu);
    const uint8_t r = static_cast<uint8_t>((argb >> 16) & 0xFFu);
    const uint8_t g = static_cast<uint8_t>((argb >> 8) & 0xFFu);
    const uint8_t b = static_cast<uint8_t>(argb & 0xFFu);

    if (a == 0xFFu)
    {
        return std::format(L"#{:02X}{:02X}{:02X}", r, g, b);
    }
    return std::format(L"#{:02X}{:02X}{:02X}{:02X}", a, r, g, b);
}

bool TryParseColor(std::wstring_view hex, uint32_t& argb) noexcept
{
    const std::string utf8 = Utf8FromUtf16(hex);
    if (utf8.empty() && ! hex.empty())
    {
        return false;
    }
    return TryParseColorUtf8(utf8, argb);
}

namespace
{
[[nodiscard]] bool HasOpaqueTopLevelMember(const Settings& settings, std::string_view key) noexcept
{
    return std::ranges::any_of(settings.persistence.opaqueTopLevelMembers,
                               [&](const std::pair<std::string, JsonValue>& member) noexcept { return member.first == key; });
}

[[nodiscard]] HRESULT AppendOpaqueTopLevelMembers(yyjson_mut_doc* doc, yyjson_mut_val* root, const Settings& settings) noexcept
{
    for (const auto& [keyText, value] : settings.persistence.opaqueTopLevelMembers)
    {
        if (keyText.empty() || keyText == "$schema" || keyText == "schemaVersion")
        {
            continue;
        }

        yyjson_mut_val* key = yyjson_mut_strncpy(doc, keyText.data(), keyText.size());
        if (! key)
        {
            return E_OUTOFMEMORY;
        }

        HRESULT valueHr        = S_OK;
        yyjson_mut_val* member = NewYyjsonFromJsonValue(doc, value, valueHr);
        if (FAILED(valueHr) || ! member)
        {
            return FAILED(valueHr) ? valueHr : E_OUTOFMEMORY;
        }
        if (! yyjson_mut_obj_add(root, key, member))
        {
            return E_OUTOFMEMORY;
        }
    }
    return S_OK;
}
} // namespace

HRESULT SaveSettingsImpl(std::wstring_view appId, Settings& settings, bool writeBaseSchema, SettingsFileStamp* writtenStamp = nullptr) noexcept
{
    if (settings.persistence.savePermission != SettingsSavePermission::Automatic)
    {
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }

    if (settings.connections)
    {
        const HRESULT connectionIdsHr = ValidateConnectionProfileIds(settings.connections.value());
        if (FAILED(connectionIdsHr))
        {
            Debug::Error(L"Settings save rejected non-canonical or duplicate connection profile IDs.");
            return connectionIdsHr;
        }
    }

    const std::filesystem::path settingsPath = GetSettingsPath(appId);
    if (settingsPath.empty())
    {
        return E_FAIL;
    }

    yyjson_mut_doc* doc = yyjson_mut_doc_new(nullptr);
    if (! doc)
    {
        return E_OUTOFMEMORY;
    }

    auto freeDoc = wil::scope_exit([&] { yyjson_mut_doc_free(doc); });

    yyjson_mut_val* root = yyjson_mut_obj(doc);
    if (! root)
    {
        return E_OUTOFMEMORY;
    }
    yyjson_mut_doc_set_root(doc, root);

    std::wstring schemaRef(L"./");
    schemaRef.append(appId);
    schemaRef.append(L".settings.schema.json");
    if (const HRESULT hr = AddStringObjectMember(doc, root, "$schema", schemaRef); FAILED(hr))
    {
        return hr;
    }

    yyjson_mut_obj_add_int(doc, root, "schemaVersion", 16);

    yyjson_mut_val* windows = nullptr;
    {
        std::vector<std::wstring> windowIds;
        windowIds.reserve(settings.windows.size());
        for (const auto& [id, _] : settings.windows)
        {
            windowIds.push_back(id);
        }
        std::sort(windowIds.begin(), windowIds.end());

        for (const auto& id : windowIds)
        {
            const auto it = settings.windows.find(id);
            if (it == settings.windows.end())
            {
                continue;
            }

            const WindowPlacement& wp = it->second;
            yyjson_mut_val* wpObj     = nullptr;
            if (const HRESULT placementHr = NewWindowPlacementObject(doc, wp, wpObj); FAILED(placementHr))
            {
                return placementHr;
            }

            std::string idUtf8;
            if (const HRESULT conversionHr = Utf8ForSettings(id, idUtf8); FAILED(conversionHr))
            {
                return conversionHr;
            }

            yyjson_mut_val* key = yyjson_mut_strncpy(doc, idUtf8.c_str(), idUtf8.size());
            if (! key)
            {
                return E_OUTOFMEMORY;
            }

            if (! windows)
            {
                windows = yyjson_mut_obj(doc);
                if (! windows)
                {
                    return E_OUTOFMEMORY;
                }
            }
            yyjson_mut_obj_add(windows, key, wpObj);
        }
    }

    if (windows)
    {
        yyjson_mut_obj_add_val(doc, root, "windows", windows);
    }

    {
        const ThemeSettings defaults{};
        const std::wstring currentThemeId = settings.theme.currentThemeId.empty() ? defaults.currentThemeId : settings.theme.currentThemeId;

        const bool writeThemeId = (currentThemeId != defaults.currentThemeId);
        const bool writeThemes  = ! settings.theme.themes.empty() || ! settings.theme.opaqueThemeEntries.empty();
        if (writeThemeId || writeThemes)
        {
            yyjson_mut_val* theme = yyjson_mut_obj(doc);
            if (! theme)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "theme", theme);

            if (writeThemeId)
            {
                if (const HRESULT hr = AddStringObjectMember(doc, theme, "currentThemeId", currentThemeId); FAILED(hr))
                {
                    return hr;
                }
            }

            if (writeThemes)
            {
                yyjson_mut_val* themeArr = yyjson_mut_arr(doc);
                if (! themeArr)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, theme, "themes", themeArr);

                std::vector<const ThemeDefinition*> defs;
                defs.reserve(settings.theme.themes.size());
                for (const ThemeDefinition& def : settings.theme.themes)
                {
                    defs.push_back(&def);
                }
                std::sort(defs.begin(), defs.end(), [](const ThemeDefinition* a, const ThemeDefinition* b) { return a->id < b->id; });

                using ThemeWriteEntry = std::variant<const ThemeDefinition*, const ThemeSettings::OpaqueEntry*>;
                std::vector<ThemeWriteEntry> entries;
                entries.reserve(defs.size() + settings.theme.opaqueThemeEntries.size());
                for (const ThemeDefinition* def : defs)
                {
                    entries.emplace_back(def);
                }

                std::vector<const ThemeSettings::OpaqueEntry*> opaqueEntries;
                opaqueEntries.reserve(settings.theme.opaqueThemeEntries.size());
                for (const ThemeSettings::OpaqueEntry& opaqueEntry : settings.theme.opaqueThemeEntries)
                {
                    opaqueEntries.push_back(&opaqueEntry);
                }
                std::stable_sort(opaqueEntries.begin(), opaqueEntries.end(), [](const auto* first, const auto* second) noexcept {
                    return first->originalIndex < second->originalIndex;
                });
                for (const ThemeSettings::OpaqueEntry* opaqueEntry : opaqueEntries)
                {
                    const size_t position = std::min(opaqueEntry->originalIndex, entries.size());
                    entries.insert(entries.begin() + static_cast<std::ptrdiff_t>(position), opaqueEntry);
                }

                for (const ThemeWriteEntry& entry : entries)
                {
                    if (const auto* opaqueEntry = std::get_if<const ThemeSettings::OpaqueEntry*>(&entry))
                    {
                        HRESULT opaqueHr       = S_OK;
                        yyjson_mut_val* opaque = NewYyjsonFromJsonValue(doc, (*opaqueEntry)->value, opaqueHr);
                        if (FAILED(opaqueHr) || ! opaque)
                        {
                            return FAILED(opaqueHr) ? opaqueHr : E_OUTOFMEMORY;
                        }
                        yyjson_mut_arr_add_val(themeArr, opaque);
                        continue;
                    }

                    const ThemeDefinition* def = std::get<const ThemeDefinition*>(entry);
                    yyjson_mut_val* defObj     = yyjson_mut_obj(doc);
                    if (! defObj)
                    {
                        return E_OUTOFMEMORY;
                    }
                    if (! yyjson_mut_obj_add_uint(doc, defObj, "formatVersion", def->formatVersion))
                    {
                        return E_OUTOFMEMORY;
                    }
                    if (const HRESULT hr = AddStringObjectMember(doc, defObj, "id", def->id); FAILED(hr))
                    {
                        return hr;
                    }
                    if (const HRESULT hr = AddStringObjectMember(doc, defObj, "name", def->name); FAILED(hr))
                    {
                        return hr;
                    }
                    if (const HRESULT hr = AddStringObjectMember(doc, defObj, "baseThemeId", def->baseThemeId); FAILED(hr))
                    {
                        return hr;
                    }

                    const auto addSources = [&](const char* memberName, const std::unordered_map<std::wstring, ThemeColorSource>& sources) noexcept -> HRESULT
                    {
                        yyjson_mut_val* object = yyjson_mut_obj(doc);
                        if (! object || ! yyjson_mut_obj_add_val(doc, defObj, memberName, object))
                        {
                            return E_OUTOFMEMORY;
                        }
                        std::vector<std::wstring> keys;
                        keys.reserve(sources.size());
                        for (const auto& [key, _] : sources)
                        {
                            keys.push_back(key);
                        }
                        std::sort(keys.begin(), keys.end());
                        for (const auto& keyText : keys)
                        {
                            const auto source = sources.find(keyText);
                            if (source == sources.end())
                            {
                                continue;
                            }
                            std::string keyUtf8;
                            if (const HRESULT conversionHr = Utf8ForSettings(keyText, keyUtf8); FAILED(conversionHr))
                            {
                                return conversionHr;
                            }
                            yyjson_mut_val* key   = yyjson_mut_strncpy(doc, keyUtf8.data(), keyUtf8.size());
                            yyjson_mut_val* value = nullptr;
                            if (! key)
                            {
                                return E_OUTOFMEMORY;
                            }
                            if (const HRESULT valueHr = NewString(doc, FormatThemeColorSource(source->second), value); FAILED(valueHr))
                            {
                                return valueHr;
                            }
                            if (! yyjson_mut_obj_add(object, key, value))
                            {
                                return E_OUTOFMEMORY;
                            }
                        }
                        return S_OK;
                    };

                    if (! def->palette.empty())
                    {
                        if (const HRESULT hr = addSources("palette", def->palette); FAILED(hr))
                        {
                            return hr;
                        }
                    }
                    if (const HRESULT hr = addSources("colors", def->colors); FAILED(hr))
                    {
                        return hr;
                    }

                    yyjson_mut_arr_add_val(themeArr, defObj);
                }
            }
        }
    }

    {
        const PluginsSettings defaults{};

        const std::wstring currentPluginId =
            settings.plugins.currentFileSystemPluginId.empty() ? defaults.currentFileSystemPluginId : settings.plugins.currentFileSystemPluginId;

        std::vector<std::wstring> disabledIds = settings.plugins.disabledPluginIds;
        std::sort(disabledIds.begin(), disabledIds.end());
        disabledIds.erase(std::unique(disabledIds.begin(), disabledIds.end()), disabledIds.end());
        std::erase_if(disabledIds, [](const std::wstring& id) { return id.empty(); });

        std::vector<std::wstring> customPaths;
        customPaths.reserve(settings.plugins.customPluginPaths.size());
        for (const auto& customPath : settings.plugins.customPluginPaths)
        {
            if (customPath.empty())
            {
                continue;
            }
            customPaths.push_back(customPath.wstring());
        }
        std::sort(customPaths.begin(), customPaths.end());
        customPaths.erase(std::unique(customPaths.begin(), customPaths.end()), customPaths.end());
        std::erase_if(customPaths, [](const std::wstring& path) { return path.empty(); });

        std::vector<std::wstring> configIds;
        configIds.reserve(settings.plugins.configurationByPluginId.size());
        for (const auto& [id, _] : settings.plugins.configurationByPluginId)
        {
            configIds.push_back(id);
        }
        std::sort(configIds.begin(), configIds.end());
        configIds.erase(std::unique(configIds.begin(), configIds.end()), configIds.end());
        std::erase_if(configIds, [](const std::wstring& id) { return id.empty(); });

        const bool writeCurrentPluginId = (currentPluginId != defaults.currentFileSystemPluginId);
        const bool writeDisabledIds     = ! disabledIds.empty();
        const bool writeCustomPaths     = ! customPaths.empty();
        const bool writeConfigs         = ! configIds.empty();

        if (writeCurrentPluginId || writeDisabledIds || writeCustomPaths || writeConfigs)
        {
            yyjson_mut_val* plugins = yyjson_mut_obj(doc);
            if (! plugins)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "plugins", plugins);

            if (writeCurrentPluginId)
            {
                if (const HRESULT hr = AddStringObjectMember(doc, plugins, "currentFileSystemPluginId", currentPluginId); FAILED(hr))
                {
                    return hr;
                }
            }

            if (writeDisabledIds)
            {
                yyjson_mut_val* disabled = yyjson_mut_arr(doc);
                if (! disabled)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, plugins, "disabledPluginIds", disabled);
                for (const auto& id : disabledIds)
                {
                    if (const HRESULT hr = AppendStringArrayValue(doc, disabled, id); FAILED(hr))
                    {
                        return hr;
                    }
                }
            }

            if (writeCustomPaths)
            {
                yyjson_mut_val* custom = yyjson_mut_arr(doc);
                if (! custom)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, plugins, "customPluginPaths", custom);
                for (const auto& customPath : customPaths)
                {
                    if (const HRESULT hr = AppendStringArrayValue(doc, custom, customPath); FAILED(hr))
                    {
                        return hr;
                    }
                }
            }

            if (writeConfigs)
            {
                yyjson_mut_val* configs = yyjson_mut_obj(doc);
                if (! configs)
                {
                    return E_OUTOFMEMORY;
                }
                bool wroteAny = false;

                for (const auto& id : configIds)
                {
                    const auto it = settings.plugins.configurationByPluginId.find(id);
                    if (it == settings.plugins.configurationByPluginId.end())
                    {
                        continue;
                    }

                    const Common::Settings::JsonValue& configValue = it->second;

                    std::string idUtf8;
                    if (const HRESULT conversionHr = Utf8ForSettings(id, idUtf8); FAILED(conversionHr))
                    {
                        return conversionHr;
                    }

                    yyjson_mut_val* key = yyjson_mut_strncpy(doc, idUtf8.c_str(), idUtf8.size());
                    if (! key)
                    {
                        return E_OUTOFMEMORY;
                    }

                    HRESULT valueHr       = S_OK;
                    yyjson_mut_val* value = NewYyjsonFromJsonValue(doc, configValue, valueHr);
                    if (! value)
                    {
                        return FAILED(valueHr) ? valueHr : E_OUTOFMEMORY;
                    }

                    yyjson_mut_obj_add(configs, key, value);
                    wroteAny = true;
                }

                if (wroteAny)
                {
                    yyjson_mut_obj_add_val(doc, plugins, "configurationByPluginId", configs);
                }
            }
        }
    }

    if (! HasOpaqueTopLevelMember(settings, "fileActions"))
    {
        if (const HRESULT hr = AddFileActionsObjectMember(doc, root, settings.fileActions); FAILED(hr))
        {
            return hr;
        }
    }

    if (! HasOpaqueTopLevelMember(settings, "userMenu"))
    {
        if (const HRESULT hr = AddUserMenuObjectMember(doc, root, settings.userMenu); FAILED(hr))
        {
            return hr;
        }
    }

    if (settings.makeFileList.has_value())
    {
        if (const HRESULT hr = AddMakeFileListObjectMember(doc, root, settings.makeFileList.value()); FAILED(hr))
        {
            return hr;
        }
    }

    {
        const ExtensionsSettings defaults{};
        const bool writeFileSystems = (settings.extensions.openWithFileSystemByExtension != defaults.openWithFileSystemByExtension);

        if (writeFileSystems)
        {
            yyjson_mut_val* extensions = yyjson_mut_obj(doc);
            if (! extensions)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "extensions", extensions);

            auto writeExtMap = [&](const char* field, const std::unordered_map<std::wstring, std::wstring>& map) -> HRESULT
            {
                yyjson_mut_val* openWith = yyjson_mut_obj(doc);
                if (! openWith)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, extensions, field, openWith);

                std::vector<std::wstring> exts;
                exts.reserve(map.size());
                for (const auto& [ext, _] : map)
                {
                    exts.push_back(ext);
                }

                std::sort(exts.begin(), exts.end());
                exts.erase(std::unique(exts.begin(), exts.end()), exts.end());

                for (const auto& ext : exts)
                {
                    if (ext.empty())
                    {
                        continue;
                    }

                    const auto it = map.find(ext);
                    if (it == map.end())
                    {
                        continue;
                    }

                    std::string extUtf8;
                    if (const HRESULT conversionHr = Utf8ForSettings(ext, extUtf8); FAILED(conversionHr))
                    {
                        return conversionHr;
                    }

                    yyjson_mut_val* key = yyjson_mut_strncpy(doc, extUtf8.c_str(), extUtf8.size());
                    if (! key)
                    {
                        return E_OUTOFMEMORY;
                    }

                    yyjson_mut_val* value = nullptr;
                    if (const HRESULT valueHr = NewString(doc, it->second, value); FAILED(valueHr))
                    {
                        return valueHr;
                    }

                    yyjson_mut_obj_add(openWith, key, value);
                }

                return S_OK;
            };

            if (writeFileSystems)
            {
                HRESULT hr = writeExtMap("openWithFileSystemByExtension", settings.extensions.openWithFileSystemByExtension);
                if (FAILED(hr))
                {
                    return hr;
                }
            }
        }
    }

    if (settings.shortcuts && ! HasOpaqueTopLevelMember(settings, "shortcuts"))
    {
        yyjson_mut_val* shortcuts = yyjson_mut_obj(doc);
        if (! shortcuts)
        {
            return E_OUTOFMEMORY;
        }
        yyjson_mut_obj_add_val(doc, root, "shortcuts", shortcuts);
        if (! yyjson_mut_obj_add_uint(doc, shortcuts, "migrationVersion", settings.shortcuts->migrationVersion))
        {
            return E_OUTOFMEMORY;
        }

        auto addBindings = [&](const char* name, const std::vector<ShortcutBinding>& bindings) -> HRESULT
        {
            yyjson_mut_val* arr = yyjson_mut_arr(doc);
            if (! arr)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, shortcuts, name, arr);

            std::vector<const ShortcutBinding*> items;
            items.reserve(bindings.size());
            for (const auto& binding : bindings)
            {
                if (binding.commandId.empty())
                {
                    continue;
                }
                items.push_back(&binding);
            }

            std::sort(items.begin(),
                      items.end(),
                      [](const ShortcutBinding* a, const ShortcutBinding* b)
            {
                if (a->keyPosition != b->keyPosition)
                {
                    return a->keyPosition < b->keyPosition;
                }
                if (a->vk != b->vk)
                {
                    return a->vk < b->vk;
                }
                if (a->modifiers != b->modifiers)
                {
                    return a->modifiers < b->modifiers;
                }
                return a->commandId < b->commandId;
            });

            for (const ShortcutBinding* binding : items)
            {
                if (! binding)
                {
                    continue;
                }

                yyjson_mut_val* obj = yyjson_mut_obj(doc);
                if (! obj)
                {
                    return E_OUTOFMEMORY;
                }

                if (binding->keyPosition != Common::Keyboard::KeyPosition::None)
                {
                    const std::string_view keyPositionText = Common::Keyboard::TokenForPosition(binding->keyPosition);
                    yyjson_mut_val* const keyPositionVal   = yyjson_mut_strncpy(doc, keyPositionText.data(), keyPositionText.size());
                    if (! keyPositionVal)
                    {
                        return E_OUTOFMEMORY;
                    }
                    yyjson_mut_obj_add_val(doc, obj, "keyPosition", keyPositionVal);
                }
                else
                {
                    const std::string vkText    = VkToStableName(binding->vk);
                    yyjson_mut_val* const vkVal = yyjson_mut_strncpy(doc, vkText.c_str(), vkText.size());
                    if (! vkVal)
                    {
                        return E_OUTOFMEMORY;
                    }
                    yyjson_mut_obj_add_val(doc, obj, "vk", vkVal);
                }

                const uint32_t modifiers = binding->modifiers & 0x7u;
                if ((modifiers & 1u) != 0u)
                {
                    yyjson_mut_obj_add_bool(doc, obj, "ctrl", true);
                }
                if ((modifiers & 2u) != 0u)
                {
                    yyjson_mut_obj_add_bool(doc, obj, "alt", true);
                }
                if ((modifiers & 4u) != 0u)
                {
                    yyjson_mut_obj_add_bool(doc, obj, "shift", true);
                }

                yyjson_mut_val* commandId = nullptr;
                if (const HRESULT commandHr = NewString(doc, binding->commandId, commandId); FAILED(commandHr))
                {
                    return commandHr;
                }
                yyjson_mut_obj_add_val(doc, obj, "commandId", commandId);
                yyjson_mut_arr_add_val(arr, obj);
            }

            return S_OK;
        };

        HRESULT hr = addBindings("application", settings.shortcuts->application);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = addBindings("functionBar", settings.shortcuts->functionBar);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = addBindings("folderView", settings.shortcuts->folderView);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = addBindings("terminal", settings.shortcuts->terminal);
        if (FAILED(hr))
        {
            return hr;
        }

        if (settings.shortcuts->applicationCollapsed)
        {
            yyjson_mut_obj_add_bool(doc, shortcuts, "applicationCollapsed", true);
        }
        if (settings.shortcuts->functionBarCollapsed)
        {
            yyjson_mut_obj_add_bool(doc, shortcuts, "functionBarCollapsed", true);
        }
        if (settings.shortcuts->folderViewCollapsed)
        {
            yyjson_mut_obj_add_bool(doc, shortcuts, "folderViewCollapsed", true);
        }
        if (settings.shortcuts->terminalCollapsed)
        {
            yyjson_mut_obj_add_bool(doc, shortcuts, "terminalCollapsed", true);
        }
        if (! settings.shortcuts->sortColumnId.empty())
        {
            yyjson_mut_val* sortColumnId = nullptr;
            if (const HRESULT sortColumnHr = NewString(doc, settings.shortcuts->sortColumnId, sortColumnId); FAILED(sortColumnHr))
            {
                return sortColumnHr;
            }
            yyjson_mut_obj_add_val(doc, shortcuts, "sortColumnId", sortColumnId);
            yyjson_mut_obj_add_bool(doc, shortcuts, "sortDescending", settings.shortcuts->sortDescending);
        }

        if (! settings.shortcuts->gridLayout.empty())
        {
            yyjson_mut_val* gridLayout = yyjson_mut_arr(doc);
            if (! gridLayout)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, shortcuts, "gridLayout", gridLayout);

            for (const auto& entry : settings.shortcuts->gridLayout)
            {
                if (entry.columnId.empty())
                {
                    continue;
                }

                yyjson_mut_val* obj = yyjson_mut_obj(doc);
                if (! obj)
                {
                    return E_OUTOFMEMORY;
                }

                yyjson_mut_val* columnId = nullptr;
                if (const HRESULT columnHr = NewString(doc, entry.columnId, columnId); FAILED(columnHr))
                {
                    return columnHr;
                }
                yyjson_mut_obj_add_val(doc, obj, "columnId", columnId);
                yyjson_mut_obj_add_uint(doc, obj, "displayIndex", entry.displayIndex);
                yyjson_mut_obj_add_real(doc, obj, "widthDip", static_cast<double>(entry.widthDip));
                yyjson_mut_arr_add_val(gridLayout, obj);
            }
        }
    }

    if (settings.terminal && settings.terminal->floatingWindow.has_value() && ! HasOpaqueTopLevelMember(settings, "terminal"))
    {
        const FloatingTerminalWindowSettings& savedWindow = settings.terminal->floatingWindow.value();
        std::unordered_set<std::wstring> tabIds;
        tabIds.reserve(savedWindow.tabs.size());
        for (const FloatingTerminalTabSettings& tab : savedWindow.tabs)
        {
            if (! IsValidTerminalPersistenceText(tab.tabId, 128u) || ! IsValidTerminalPersistenceText(tab.profileId, 256u) ||
                ! IsValidTerminalPersistenceText(tab.providerId, 256u) || ! IsValidTerminalPersistenceText(tab.canonicalPath, 32'767u) ||
                ! tabIds.emplace(tab.tabId).second)
            {
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }
        }
        if (! savedWindow.activeTabId.empty() && ! tabIds.contains(savedWindow.activeTabId))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        yyjson_mut_val* terminal  = yyjson_mut_obj(doc);
        yyjson_mut_val* floating  = yyjson_mut_obj(doc);
        yyjson_mut_val* placement = nullptr;
        yyjson_mut_val* tabs      = yyjson_mut_arr(doc);
        if (! terminal || ! floating || ! tabs)
        {
            return E_OUTOFMEMORY;
        }
        if (const HRESULT placementHr = NewWindowPlacementObject(doc, savedWindow.placement, placement); FAILED(placementHr))
        {
            return placementHr;
        }
        if (! yyjson_mut_obj_add_val(doc, root, "terminal", terminal) || ! yyjson_mut_obj_add_val(doc, terminal, "floatingWindow", floating) ||
            ! yyjson_mut_obj_add_val(doc, floating, "placement", placement) ||
            ! yyjson_mut_obj_add_bool(doc, floating, "wasOpenAtCleanShutdown", savedWindow.wasOpenAtCleanShutdown) ||
            ! yyjson_mut_obj_add_val(doc, floating, "tabs", tabs))
        {
            return E_OUTOFMEMORY;
        }
        if (! savedWindow.activeTabId.empty())
        {
            const HRESULT activeHr = AddStringObjectMember(doc, floating, "activeTabId", savedWindow.activeTabId);
            if (FAILED(activeHr))
            {
                return activeHr;
            }
        }
        for (const FloatingTerminalTabSettings& tab : savedWindow.tabs)
        {
            yyjson_mut_val* item = yyjson_mut_obj(doc);
            if (! item || ! yyjson_mut_arr_add_val(tabs, item))
            {
                return E_OUTOFMEMORY;
            }
            if (const HRESULT hr = AddStringObjectMember(doc, item, "tabId", tab.tabId); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = AddStringObjectMember(doc, item, "profileId", tab.profileId); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = AddStringObjectMember(doc, item, "providerId", tab.providerId); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = AddStringObjectMember(doc, item, "canonicalPath", tab.canonicalPath); FAILED(hr))
            {
                return hr;
            }
        }
    }

    if (settings.mainMenu)
    {
        const MainMenuState defaults{};
        const bool writeMenuBarVisible     = (settings.mainMenu->menuBarVisible != defaults.menuBarVisible);
        const bool writeFunctionBarVisible = (settings.mainMenu->functionBarVisible != defaults.functionBarVisible);
        if (writeMenuBarVisible || writeFunctionBarVisible)
        {
            yyjson_mut_val* mainMenu = yyjson_mut_obj(doc);
            if (! mainMenu)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "mainMenu", mainMenu);

            if (writeMenuBarVisible)
            {
                yyjson_mut_obj_add_bool(doc, mainMenu, "menuBarVisible", settings.mainMenu->menuBarVisible);
            }
            if (writeFunctionBarVisible)
            {
                yyjson_mut_obj_add_bool(doc, mainMenu, "functionBarVisible", settings.mainMenu->functionBarVisible);
            }
        }
    }

    if (settings.startup)
    {
        const StartupSettings defaults{};
        const bool writeShowSplash = (settings.startup->showSplash != defaults.showSplash);
        if (writeShowSplash)
        {
            yyjson_mut_val* startup = yyjson_mut_obj(doc);
            if (! startup)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "startup", startup);
            yyjson_mut_obj_add_bool(doc, startup, "showSplash", settings.startup->showSplash);
        }
    }

    if (settings.ui)
    {
        const UiSettings defaults{};
        const bool writeCompactMode    = (settings.ui->compactMode != defaults.compactMode);
        const bool writeReducedMotion  = (settings.ui->reducedMotion != defaults.reducedMotion);
        const bool writeWindowBackdrop = (settings.ui->windowBackdrop != defaults.windowBackdrop);
        const bool writeLanguage       = (settings.ui->language != defaults.language);
        if (writeCompactMode || writeReducedMotion || writeWindowBackdrop || writeLanguage)
        {
            yyjson_mut_val* ui = yyjson_mut_obj(doc);
            if (! ui)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "ui", ui);

            if (writeCompactMode)
            {
                yyjson_mut_obj_add_bool(doc, ui, "compactMode", settings.ui->compactMode);
            }
            if (writeReducedMotion)
            {
                yyjson_mut_obj_add_str(doc, ui, "reducedMotion", ReducedMotionModeToString(settings.ui->reducedMotion));
            }
            if (writeWindowBackdrop)
            {
                yyjson_mut_obj_add_str(doc, ui, "windowBackdrop", WindowBackdropModeToString(settings.ui->windowBackdrop));
            }
            if (writeLanguage)
            {
                if (const HRESULT hr = AddStringObjectMember(doc, ui, "language", settings.ui->language); FAILED(hr))
                {
                    return hr;
                }
            }
        }
    }

    if (settings.mouse)
    {
        const MouseSettings defaults{};
        const bool writeFocusFollowsPointer = settings.mouse->focusFollowsPointer != defaults.focusFollowsPointer;
        const bool writeFocusFollowsPointerWhenTerminalOpen =
            settings.mouse->focusFollowsPointerWhenTerminalOpen != defaults.focusFollowsPointerWhenTerminalOpen;
        if (writeFocusFollowsPointer || writeFocusFollowsPointerWhenTerminalOpen)
        {
            yyjson_mut_val* mouse = yyjson_mut_obj(doc);
            if (! mouse)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "mouse", mouse);
            if (writeFocusFollowsPointer)
            {
                yyjson_mut_obj_add_bool(doc, mouse, "focusFollowsPointer", settings.mouse->focusFollowsPointer);
            }
            if (writeFocusFollowsPointerWhenTerminalOpen)
            {
                yyjson_mut_obj_add_bool(doc, mouse, "focusFollowsPointerWhenTerminalOpen", settings.mouse->focusFollowsPointerWhenTerminalOpen);
            }
        }
    }

    if (settings.cache)
    {
        const DirectoryInfoCacheSettings& directoryInfoSettings = settings.cache->directoryInfo;

        yyjson_mut_val* cache         = nullptr;
        yyjson_mut_val* directoryInfo = nullptr;
        bool wroteDirectoryInfo       = false;

        auto ensureDirectoryInfo = [&]() noexcept -> bool
        {
            if (! cache)
            {
                cache = yyjson_mut_obj(doc);
                if (! cache)
                {
                    return false;
                }
            }
            if (! directoryInfo)
            {
                directoryInfo = yyjson_mut_obj(doc);
                if (! directoryInfo)
                {
                    return false;
                }
            }
            return true;
        };

        if (directoryInfoSettings.maxBytes && *directoryInfoSettings.maxBytes > 0)
        {
            if (! ensureDirectoryInfo())
            {
                return E_OUTOFMEMORY;
            }

            // Persist as KiB so the JSON is readable and matches the accepted input format.
            const uint64_t valueBytes = *directoryInfoSettings.maxBytes;
            const uint64_t kiloBytes  = (valueBytes + 1023ull) / 1024ull;
            if (kiloBytes <= static_cast<uint64_t>(std::numeric_limits<int64_t>::max()))
            {
                yyjson_mut_obj_add_int(doc, directoryInfo, "maxBytes", static_cast<int64_t>(kiloBytes));
            }
            else
            {
                yyjson_mut_obj_add_int(doc, directoryInfo, "maxBytes", std::numeric_limits<int64_t>::max());
            }
            wroteDirectoryInfo = true;
        }

        if (directoryInfoSettings.maxWatchers)
        {
            if (! ensureDirectoryInfo())
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_int(doc, directoryInfo, "maxWatchers", static_cast<int64_t>(*directoryInfoSettings.maxWatchers));
            wroteDirectoryInfo = true;
        }

        if (directoryInfoSettings.mruWatched)
        {
            if (! ensureDirectoryInfo())
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_int(doc, directoryInfo, "mruWatched", static_cast<int64_t>(*directoryInfoSettings.mruWatched));
            wroteDirectoryInfo = true;
        }

        if (wroteDirectoryInfo && cache && directoryInfo)
        {
            yyjson_mut_obj_add_val(doc, cache, "directoryInfo", directoryInfo);
            yyjson_mut_obj_add_val(doc, root, "cache", cache);
        }
    }

    if (settings.folders && ! settings.folders->items.empty())
    {
        const FoldersSettings defaults{};

        std::vector<const FolderPane*> panes;
        panes.reserve(settings.folders->items.size());
        for (const auto& pane : settings.folders->items)
        {
            if (pane.slot.empty() || pane.current.empty())
            {
                continue;
            }
            panes.push_back(&pane);
        }

        if (! panes.empty())
        {
            yyjson_mut_val* folders = yyjson_mut_obj(doc);
            if (! folders)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "folders", folders);

            std::sort(panes.begin(), panes.end(), [](const FolderPane* a, const FolderPane* b) { return a->slot < b->slot; });

            const std::wstring defaultActiveSlot = panes.front()->slot;
            const std::wstring activeSlot        = settings.folders->active.empty() ? defaultActiveSlot : settings.folders->active;
            if (! activeSlot.empty() && activeSlot != defaultActiveSlot)
            {
                if (const HRESULT hr = AddStringObjectMember(doc, folders, "active", activeSlot); FAILED(hr))
                {
                    return hr;
                }
            }

            const float splitRatio                = std::clamp(settings.folders->layout.splitRatio, 0.0f, 1.0f);
            const bool writeSplitRatio            = (std::abs(splitRatio - defaults.layout.splitRatio) > 0.0001f);
            const bool writeZoomedPane            = settings.folders->layout.zoomedPane.has_value() && ! settings.folders->layout.zoomedPane.value().empty();
            const bool writeZoomRestoreSplitRatio = settings.folders->layout.zoomRestoreSplitRatio.has_value();

            if (writeSplitRatio || writeZoomedPane || writeZoomRestoreSplitRatio)
            {
                yyjson_mut_val* layout = yyjson_mut_obj(doc);
                if (! layout)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, folders, "layout", layout);

                if (writeSplitRatio)
                {
                    yyjson_mut_obj_add_real(doc, layout, "splitRatio", static_cast<double>(splitRatio));
                }
                if (writeZoomedPane)
                {
                    if (const HRESULT hr = AddStringObjectMember(doc, layout, "zoomedPane", settings.folders->layout.zoomedPane.value()); FAILED(hr))
                    {
                        return hr;
                    }
                }
                if (writeZoomRestoreSplitRatio)
                {
                    const float zoomRestoreSplitRatio = std::clamp(settings.folders->layout.zoomRestoreSplitRatio.value(), 0.0f, 1.0f);
                    yyjson_mut_obj_add_real(doc, layout, "zoomRestoreSplitRatio", static_cast<double>(zoomRestoreSplitRatio));
                }
            }

            if (settings.folders->showHiddenFiles != defaults.showHiddenFiles)
            {
                yyjson_mut_obj_add_bool(doc, folders, "showHiddenFiles", settings.folders->showHiddenFiles);
            }
            if (settings.folders->showSystemFiles != defaults.showSystemFiles)
            {
                yyjson_mut_obj_add_bool(doc, folders, "showSystemFiles", settings.folders->showSystemFiles);
            }

            const uint32_t historyMax = std::clamp(settings.folders->historyMax, 1u, 50u);
            if (historyMax != defaults.historyMax)
            {
                yyjson_mut_obj_add_int(doc, folders, "historyMax", static_cast<int64_t>(historyMax));
            }

            {
                yyjson_mut_val* history = yyjson_mut_arr(doc);
                if (! history)
                {
                    return E_OUTOFMEMORY;
                }
                size_t historyWritten = 0;
                for (const auto& entry : settings.folders->history)
                {
                    if (entry.empty())
                    {
                        continue;
                    }

                    if (const HRESULT hr = AppendStringArrayValue(doc, history, entry.wstring()); FAILED(hr))
                    {
                        return hr;
                    }
                    ++historyWritten;
                    if (historyWritten >= static_cast<size_t>(historyMax))
                    {
                        break;
                    }
                }

                if (historyWritten > 0)
                {
                    yyjson_mut_obj_add_val(doc, folders, "history", history);
                }
            }

            if (! settings.folders->historyFilters.empty() && ! settings.folders->history.empty())
            {
                yyjson_mut_val* filters = yyjson_mut_arr(doc);
                if (! filters)
                {
                    return E_OUTOFMEMORY;
                }

                size_t written        = 0;
                size_t historyWritten = 0;
                for (const auto& historyPath : settings.folders->history)
                {
                    if (historyPath.empty())
                    {
                        continue;
                    }

                    ++historyWritten;
                    if (historyWritten > static_cast<size_t>(historyMax))
                    {
                        break;
                    }

                    const auto it = std::find_if(settings.folders->historyFilters.begin(),
                                                 settings.folders->historyFilters.end(),
                                                 [&](const Common::Settings::FolderHistoryFilterState& state) noexcept
                    { return OrdinalString::EqualsNoCasePath(state.path, historyPath); });
                    if (it == settings.folders->historyFilters.end())
                    {
                        continue;
                    }

                    if (! it->enabled && it->text.empty())
                    {
                        continue;
                    }

                    yyjson_mut_val* item = yyjson_mut_obj(doc);
                    if (! item)
                    {
                        return E_OUTOFMEMORY;
                    }

                    if (const HRESULT hr = AddStringObjectMember(doc, item, "path", historyPath.wstring()); FAILED(hr))
                    {
                        return hr;
                    }
                    if (it->enabled)
                    {
                        yyjson_mut_obj_add_bool(doc, item, "enabled", it->enabled);
                    }
                    if (! it->text.empty())
                    {
                        if (const HRESULT hr = AddStringObjectMember(doc, item, "text", it->text); FAILED(hr))
                        {
                            return hr;
                        }
                    }

                    yyjson_mut_arr_add_val(filters, item);
                    ++written;
                    if (written >= static_cast<size_t>(historyMax))
                    {
                        break;
                    }
                }

                if (written > 0)
                {
                    yyjson_mut_obj_add_val(doc, folders, "historyFilters", filters);
                }
            }

            yyjson_mut_val* items = yyjson_mut_arr(doc);
            if (! items)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, folders, "items", items);

            for (const FolderPane* pane : panes)
            {
                yyjson_mut_val* paneObj = yyjson_mut_obj(doc);
                if (! paneObj)
                {
                    return E_OUTOFMEMORY;
                }
                if (const HRESULT hr = AddStringObjectMember(doc, paneObj, "slot", pane->slot); FAILED(hr))
                {
                    return hr;
                }
                if (const HRESULT hr = AddStringObjectMember(doc, paneObj, "current", pane->current.wstring()); FAILED(hr))
                {
                    return hr;
                }

                const FolderViewSettings viewDefaults{};

                yyjson_mut_val* view = yyjson_mut_obj(doc);
                if (! view)
                {
                    return E_OUTOFMEMORY;
                }
                bool wroteView = false;

                if (pane->view.display != viewDefaults.display)
                {
                    yyjson_mut_obj_add_str(doc, view, "display", FolderDisplayModeToString(pane->view.display));
                    wroteView = true;
                }

                if (pane->view.sortBy != viewDefaults.sortBy)
                {
                    yyjson_mut_obj_add_str(doc, view, "sortBy", FolderSortByToString(pane->view.sortBy));
                    wroteView = true;
                }

                const FolderSortDirection defaultDirection = DefaultFolderSortDirection(pane->view.sortBy);
                if (pane->view.sortDirection != defaultDirection)
                {
                    yyjson_mut_obj_add_str(doc, view, "sortDirection", FolderSortDirectionToString(pane->view.sortDirection));
                    wroteView = true;
                }

                if (pane->view.fileExtensionsVisible != viewDefaults.fileExtensionsVisible)
                {
                    yyjson_mut_obj_add_bool(doc, view, "fileExtensionsVisible", pane->view.fileExtensionsVisible);
                    wroteView = true;
                }

                const uint32_t thumbnailSizeDip = Common::Settings::Thumbnail::NormalizeSizeDip(pane->view.thumbnailSizeDip);
                if (thumbnailSizeDip != viewDefaults.thumbnailSizeDip)
                {
                    yyjson_mut_obj_add_uint(doc, view, "thumbnailSizeDip", thumbnailSizeDip);
                    wroteView = true;
                }

                if (pane->view.navigationBarVisible != viewDefaults.navigationBarVisible)
                {
                    yyjson_mut_obj_add_bool(doc, view, "navigationBarVisible", pane->view.navigationBarVisible);
                    wroteView = true;
                }

                if (pane->view.filterBarVisible != viewDefaults.filterBarVisible)
                {
                    yyjson_mut_obj_add_bool(doc, view, "filterBarVisible", pane->view.filterBarVisible);
                    wroteView = true;
                }

                if (pane->view.statusBarVisible != viewDefaults.statusBarVisible)
                {
                    yyjson_mut_obj_add_bool(doc, view, "statusBarVisible", pane->view.statusBarVisible);
                    wroteView = true;
                }

                if (wroteView)
                {
                    yyjson_mut_obj_add_val(doc, paneObj, "view", view);
                }

                yyjson_mut_arr_add_val(items, paneObj);
            }
        }
    }

    if (settings.monitor)
    {
        const MonitorSettings defaults{};

        yyjson_mut_val* monitor = nullptr;

        auto ensureMonitor = [&]() noexcept -> bool
        {
            if (! monitor)
            {
                monitor = yyjson_mut_obj(doc);
                if (! monitor)
                {
                    return false;
                }
            }
            return true;
        };

        yyjson_mut_val* menu = yyjson_mut_obj(doc);
        if (! menu)
        {
            return E_OUTOFMEMORY;
        }
        bool wroteMenu = false;
        if (settings.monitor->menu.toolbarVisible != defaults.menu.toolbarVisible)
        {
            yyjson_mut_obj_add_bool(doc, menu, "toolbarVisible", settings.monitor->menu.toolbarVisible);
            wroteMenu = true;
        }
        if (settings.monitor->menu.lineNumbersVisible != defaults.menu.lineNumbersVisible)
        {
            yyjson_mut_obj_add_bool(doc, menu, "lineNumbersVisible", settings.monitor->menu.lineNumbersVisible);
            wroteMenu = true;
        }
        if (settings.monitor->menu.alwaysOnTop != defaults.menu.alwaysOnTop)
        {
            yyjson_mut_obj_add_bool(doc, menu, "alwaysOnTop", settings.monitor->menu.alwaysOnTop);
            wroteMenu = true;
        }
        if (settings.monitor->menu.showIds != defaults.menu.showIds)
        {
            yyjson_mut_obj_add_bool(doc, menu, "showIds", settings.monitor->menu.showIds);
            wroteMenu = true;
        }
        if (settings.monitor->menu.autoScroll != defaults.menu.autoScroll)
        {
            yyjson_mut_obj_add_bool(doc, menu, "autoScroll", settings.monitor->menu.autoScroll);
            wroteMenu = true;
        }

        if (wroteMenu)
        {
            if (! ensureMonitor())
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, monitor, "menu", menu);
        }

        yyjson_mut_val* filter = yyjson_mut_obj(doc);
        if (! filter)
        {
            return E_OUTOFMEMORY;
        }
        bool wroteFilter    = false;
        const uint32_t mask = settings.monitor->filter.mask & 63u;
        if (mask != (defaults.filter.mask & 63u))
        {
            yyjson_mut_obj_add_int(doc, filter, "mask", static_cast<int>(mask));
            wroteFilter = true;
        }
        if (settings.monitor->filter.preset != defaults.filter.preset)
        {
            yyjson_mut_obj_add_str(doc, filter, "preset", PresetToString(settings.monitor->filter.preset));
            wroteFilter = true;
        }

        if (wroteFilter)
        {
            if (! ensureMonitor())
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, monitor, "filter", filter);
        }

        yyjson_mut_val* retention = yyjson_mut_obj(doc);
        if (! retention)
        {
            return E_OUTOFMEMORY;
        }
        bool wroteRetention = false;
        if (settings.monitor->retention.maxQueuedEvents != defaults.retention.maxQueuedEvents)
        {
            yyjson_mut_obj_add_uint(doc, retention, "maxQueuedEvents", settings.monitor->retention.maxQueuedEvents);
            wroteRetention = true;
        }
        if (settings.monitor->retention.maxRetainedLines != defaults.retention.maxRetainedLines)
        {
            yyjson_mut_obj_add_uint(doc, retention, "maxRetainedLines", settings.monitor->retention.maxRetainedLines);
            wroteRetention = true;
        }
        if (settings.monitor->retention.maxRetainedTextBytes != defaults.retention.maxRetainedTextBytes)
        {
            yyjson_mut_obj_add_uint(doc, retention, "maxRetainedTextBytes", settings.monitor->retention.maxRetainedTextBytes);
            wroteRetention = true;
        }
        if (settings.monitor->retention.maxSearchMatches != defaults.retention.maxSearchMatches)
        {
            yyjson_mut_obj_add_uint(doc, retention, "maxSearchMatches", settings.monitor->retention.maxSearchMatches);
            wroteRetention = true;
        }

        if (wroteRetention)
        {
            if (! ensureMonitor())
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, monitor, "retention", retention);
        }

        if (monitor)
        {
            yyjson_mut_obj_add_val(doc, root, "monitor", monitor);
        }
    }

    if (settings.connections)
    {
        const Common::Settings::ConnectionsSettings defaults;
        const auto isQuickConnect = [&](const Common::Settings::ConnectionProfile& profile) noexcept
        { return profile.id == Common::Settings::kQuickConnectConnectionId; };

        const auto isAwsS3Profile = [&](const Common::Settings::ConnectionProfile& profile) noexcept
        { return profile.pluginId == L"builtin/file-system-s3" || profile.pluginId == L"builtin/file-system-s3table"; };
        const auto isHostOptionalProfile = [&](const Common::Settings::ConnectionProfile& profile) noexcept
        {
            return isAwsS3Profile(profile) || profile.pluginId == L"builtin/file-system-onedrive-personal" ||
                   profile.pluginId == L"builtin/file-system-onedrive-business" || profile.pluginId == L"builtin/file-system-gdrive";
        };

        const auto isProfilePersistable = [&](const Common::Settings::ConnectionProfile& profile) noexcept
        {
            if (isQuickConnect(profile))
            {
                return false;
            }
            if (profile.id.empty() || profile.name.empty() || profile.pluginId.empty())
            {
                return false;
            }
            if (profile.host.empty() && ! isHostOptionalProfile(profile))
            {
                return false;
            }
            return true;
        };

        const auto prunedConnectionExtraForPersist = [&](const Common::Settings::ConnectionProfile& profile) noexcept -> Common::Settings::JsonValue
        {
            Common::Settings::JsonValue pruned;

            const auto* objPtr = std::get_if<Common::Settings::JsonValue::ObjectPtr>(&profile.extra.value);
            if (! objPtr || ! *objPtr)
            {
                pruned.value = std::monostate{};
                return pruned;
            }

            const bool isS3      = profile.pluginId == L"builtin/file-system-s3";
            const bool isS3Table = profile.pluginId == L"builtin/file-system-s3table";
            const bool isAwsS3   = isS3 || isS3Table;
            const bool isImap    = profile.pluginId == L"builtin/file-system-imap";

            auto obj = std::make_shared<Common::Settings::JsonObject>();
            obj->members.reserve((*objPtr)->members.size());

            for (const auto& [k, v] : (*objPtr)->members)
            {
                if (k == "sshPrivateKey" || k == "sshKnownHosts")
                {
                    if (const auto* str = std::get_if<std::string>(&v.value); str && str->empty())
                    {
                        continue;
                    }
                }

                if (isAwsS3)
                {
                    if (k == "endpointOverride")
                    {
                        if (const auto* str = std::get_if<std::string>(&v.value); str && str->empty())
                        {
                            continue;
                        }
                    }

                    if (k == "useHttps" || k == "verifyTls" || (isS3 && k == "useVirtualAddressing"))
                    {
                        if (const auto* b = std::get_if<bool>(&v.value); b && *b)
                        {
                            continue;
                        }
                    }
                }

                if (isImap && k == "ignoreSslTrust")
                {
                    if (const auto* b = std::get_if<bool>(&v.value); b && ! *b)
                    {
                        continue;
                    }
                }

                obj->members.emplace_back(k, v);
            }

            if (obj->members.empty())
            {
                pruned.value = std::monostate{};
                return pruned;
            }

            pruned.value = std::move(obj);
            return pruned;
        };

        const bool hasProfilesToPersist =
            std::any_of(settings.connections->items.begin(),
                        settings.connections->items.end(),
                        [&](const Common::Settings::ConnectionProfile& profile) noexcept { return isProfilePersistable(profile); });

        const bool wroteConnections = hasProfilesToPersist || settings.connections->bypassWindowsHello != defaults.bypassWindowsHello ||
                                      settings.connections->allowInsecureTlsInAutomation != defaults.allowInsecureTlsInAutomation ||
                                      settings.connections->windowsHelloReauthTimeoutMinute != defaults.windowsHelloReauthTimeoutMinute;

        if (wroteConnections)
        {
            yyjson_mut_val* connections = yyjson_mut_obj(doc);
            if (! connections)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "connections", connections);

            if (settings.connections->bypassWindowsHello != defaults.bypassWindowsHello)
            {
                yyjson_mut_obj_add_bool(doc, connections, "bypassWindowsHello", settings.connections->bypassWindowsHello);
            }

            if (settings.connections->allowInsecureTlsInAutomation != defaults.allowInsecureTlsInAutomation)
            {
                yyjson_mut_obj_add_bool(doc, connections, "allowInsecureTlsInAutomation", settings.connections->allowInsecureTlsInAutomation);
            }

            if (settings.connections->windowsHelloReauthTimeoutMinute != defaults.windowsHelloReauthTimeoutMinute)
            {
                yyjson_mut_obj_add_uint(doc, connections, "windowsHelloReauthTimeoutMinute", settings.connections->windowsHelloReauthTimeoutMinute);
            }

            if (hasProfilesToPersist)
            {
                yyjson_mut_val* items = yyjson_mut_arr(doc);
                if (! items)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, connections, "items", items);

                const Common::Settings::ConnectionProfile profileDefaults{};

                for (const auto& profile : settings.connections->items)
                {
                    if (! isProfilePersistable(profile))
                    {
                        continue;
                    }

                    yyjson_mut_val* item = yyjson_mut_obj(doc);
                    if (! item)
                    {
                        return E_OUTOFMEMORY;
                    }

                    if (const HRESULT hr = AddStringObjectMember(doc, item, "id", profile.id); FAILED(hr))
                    {
                        return hr;
                    }
                    if (const HRESULT hr = AddStringObjectMember(doc, item, "name", profile.name); FAILED(hr))
                    {
                        return hr;
                    }
                    if (const HRESULT hr = AddStringObjectMember(doc, item, "pluginId", profile.pluginId); FAILED(hr))
                    {
                        return hr;
                    }
                    if (! profile.host.empty())
                    {
                        if (const HRESULT hr = AddStringObjectMember(doc, item, "host", profile.host); FAILED(hr))
                        {
                            return hr;
                        }
                    }
                    if (profile.port != 0)
                    {
                        yyjson_mut_obj_add_uint(doc, item, "port", profile.port);
                    }
                    if (! profile.initialPath.empty() && profile.initialPath != profileDefaults.initialPath)
                    {
                        if (const HRESULT hr = AddStringObjectMember(doc, item, "initialPath", profile.initialPath); FAILED(hr))
                        {
                            return hr;
                        }
                    }

                    if (! profile.userName.empty())
                    {
                        if (const HRESULT hr = AddStringObjectMember(doc, item, "userName", profile.userName); FAILED(hr))
                        {
                            return hr;
                        }
                    }

                    if (profile.authMode != profileDefaults.authMode)
                    {
                        yyjson_mut_obj_add_str(doc, item, "authMode", ConnectionAuthModeToString(profile.authMode));
                    }

                    if (profile.savePassword != profileDefaults.savePassword)
                    {
                        yyjson_mut_obj_add_bool(doc, item, "savePassword", profile.savePassword);
                    }

                    if (profile.requireWindowsHello != profileDefaults.requireWindowsHello)
                    {
                        yyjson_mut_obj_add_bool(doc, item, "requireWindowsHello", profile.requireWindowsHello);
                    }

                    if (! std::holds_alternative<std::monostate>(profile.extra.value))
                    {
                        const Common::Settings::JsonValue prunedExtra = prunedConnectionExtraForPersist(profile);
                        if (! std::holds_alternative<std::monostate>(prunedExtra.value))
                        {
                            HRESULT extraHr       = S_OK;
                            yyjson_mut_val* extra = NewYyjsonFromJsonValue(doc, prunedExtra, extraHr);
                            if (! extra)
                            {
                                return FAILED(extraHr) ? extraHr : E_OUTOFMEMORY;
                            }
                            yyjson_mut_obj_add_val(doc, item, "extra", extra);
                        }
                    }

                    yyjson_mut_arr_add_val(items, item);
                }
            }
        }
    }

    if (settings.confirmations && HasNonDefaultConfirmationSettings(*settings.confirmations))
    {
        yyjson_mut_val* confirmations = yyjson_mut_obj_add_obj(doc, root, "confirmations");
        yyjson_mut_val* confirmOn     = confirmations ? yyjson_mut_obj_add_obj(doc, confirmations, "confirmOn") : nullptr;
        if (! confirmOn)
        {
            return E_OUTOFMEMORY;
        }
        if (! VisitConfirmationFields(settings.confirmations->confirmOn, [doc, confirmOn](const char* key, bool enabled) noexcept {
            return ! enabled || yyjson_mut_obj_add_bool(doc, confirmOn, key, true);
        }))
            return E_OUTOFMEMORY;
    }

    if (settings.fileOperations)
    {
        const Common::Settings::FileOperationsSettings defaults{};
        const bool wroteFileOperations = HasNonDefaultFileOperationsSettings(settings.fileOperations.value());

        if (wroteFileOperations)
        {
            yyjson_mut_val* fileOperations = yyjson_mut_obj(doc);
            if (! fileOperations)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "fileOperations", fileOperations);

            if (const auto& roots = settings.fileOperations->verifiedSmbDeleteSourceRoots; ! roots.empty())
            {
                yyjson_mut_val* items = yyjson_mut_obj_add_arr(doc, fileOperations, "verifiedSmbDeleteSourceRoots");
                if (! items)
                    return E_OUTOFMEMORY;

                for (const auto& entry : roots)
                {
                    yyjson_mut_val* item = yyjson_mut_obj(doc);
                    if (! item)
                        return E_OUTOFMEMORY;
                    if (const HRESULT hr = AddStringObjectMember(doc, item, "path", entry.path); FAILED(hr))
                        return hr;

                    const auto indexText = std::format("{:016X}", entry.directoryFileIndex);
                    if (! yyjson_mut_obj_add_uint(doc, item, "volumeSerialNumber", entry.volumeSerialNumber) ||
                        ! yyjson_mut_obj_add_strncpy(doc, item, "directoryFileIndex", indexText.data(), indexText.size()) ||
                        ! yyjson_mut_arr_add_val(items, item))
                        return E_OUTOFMEMORY;
                }
            }

            if (settings.fileOperations->autoDismissSuccess != defaults.autoDismissSuccess)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "autoDismissSuccess", settings.fileOperations->autoDismissSuccess);
            }

            if (settings.fileOperations->showInformationalNotes != defaults.showInformationalNotes)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "showInformationalNotes", settings.fileOperations->showInformationalNotes);
            }

            if (settings.fileOperations->mirrorDecisionsInPane != defaults.mirrorDecisionsInPane)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "mirrorDecisionsInPane", settings.fileOperations->mirrorDecisionsInPane);
            }

            if (settings.fileOperations->popupFooterOnly != defaults.popupFooterOnly)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "popupFooterOnly", settings.fileOperations->popupFooterOnly);
            }

            if (settings.fileOperations->popupCompactDensity != defaults.popupCompactDensity)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "popupCompactDensity", settings.fileOperations->popupCompactDensity);
            }

            if (settings.fileOperations->popupThroughputExpanded != defaults.popupThroughputExpanded)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "popupThroughputExpanded", settings.fileOperations->popupThroughputExpanded);
            }
            if (settings.fileOperations->queueNewTasks != defaults.queueNewTasks)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "queueNewTasks", settings.fileOperations->queueNewTasks);
            }

            if (settings.fileOperations->verifyAfterCopy != defaults.verifyAfterCopy)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "verifyAfterCopy", settings.fileOperations->verifyAfterCopy);
            }

            if (settings.fileOperations->copyLinkPolicy != defaults.copyLinkPolicy)
            {
                const char* policy = settings.fileOperations->copyLinkPolicy == FileOperationsCopyLinkPolicy::Preserve ? "preserve" : "skip";
                yyjson_mut_obj_add_str(doc, fileOperations, "copyLinkPolicy", policy);
            }

            if (settings.fileOperations->maxParallelTransfers != defaults.maxParallelTransfers)
            {
                yyjson_mut_obj_add_uint(doc, fileOperations, "maxParallelTransfers", std::clamp(settings.fileOperations->maxParallelTransfers, 1u, 16u));
            }
            if (settings.fileOperations->crossFsBridgeBufferSizeKB != defaults.crossFsBridgeBufferSizeKB)
            {
                yyjson_mut_obj_add_uint(
                    doc, fileOperations, "crossFsBridgeBufferSizeKB", std::clamp(settings.fileOperations->crossFsBridgeBufferSizeKB, 512u, 16384u));
            }

            if (settings.fileOperations->defaultBandwidthLimitBytesPerSecond != defaults.defaultBandwidthLimitBytesPerSecond)
            {
                yyjson_mut_obj_add_uint(
                    doc, fileOperations, "defaultBandwidthLimitBytesPerSecond", settings.fileOperations->defaultBandwidthLimitBytesPerSecond);
            }

            if (settings.fileOperations->maxDiagnosticsLogFiles != defaults.maxDiagnosticsLogFiles)
            {
                yyjson_mut_obj_add_uint(doc, fileOperations, "maxDiagnosticsLogFiles", settings.fileOperations->maxDiagnosticsLogFiles);
            }

            if (settings.fileOperations->diagnosticsInfoEnabled != defaults.diagnosticsInfoEnabled)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "diagnosticsInfoEnabled", settings.fileOperations->diagnosticsInfoEnabled);
            }

            if (settings.fileOperations->diagnosticsDebugEnabled != defaults.diagnosticsDebugEnabled)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "diagnosticsDebugEnabled", settings.fileOperations->diagnosticsDebugEnabled);
            }

            if (settings.fileOperations->maxIssueReportFiles.has_value())
            {
                yyjson_mut_obj_add_uint(doc, fileOperations, "maxIssueReportFiles", settings.fileOperations->maxIssueReportFiles.value());
            }

            if (settings.fileOperations->maxDiagnosticsInMemory.has_value())
            {
                yyjson_mut_obj_add_uint(doc, fileOperations, "maxDiagnosticsInMemory", settings.fileOperations->maxDiagnosticsInMemory.value());
            }

            if (settings.fileOperations->maxDiagnosticsPerFlush.has_value())
            {
                yyjson_mut_obj_add_uint(doc, fileOperations, "maxDiagnosticsPerFlush", settings.fileOperations->maxDiagnosticsPerFlush.value());
            }

            if (settings.fileOperations->diagnosticsFlushIntervalMs.has_value())
            {
                yyjson_mut_obj_add_uint(doc, fileOperations, "diagnosticsFlushIntervalMs", settings.fileOperations->diagnosticsFlushIntervalMs.value());
            }

            if (settings.fileOperations->diagnosticsCleanupIntervalMs.has_value())
            {
                yyjson_mut_obj_add_uint(doc, fileOperations, "diagnosticsCleanupIntervalMs", settings.fileOperations->diagnosticsCleanupIntervalMs.value());
            }

            if (! settings.fileOperations->issuesPaneSortColumnId.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, fileOperations, "issuesPaneSortColumnId", settings.fileOperations->issuesPaneSortColumnId);
                    FAILED(hr))
                {
                    return hr;
                }
            }

            if (! settings.fileOperations->issuesPaneSortColumnId.empty() ||
                settings.fileOperations->issuesPaneSortDescending != FileOperationsSettings{}.issuesPaneSortDescending)
            {
                yyjson_mut_obj_add_bool(doc, fileOperations, "issuesPaneSortDescending", settings.fileOperations->issuesPaneSortDescending);
            }

            if (! settings.fileOperations->issuesPaneGridLayout.empty())
            {
                yyjson_mut_val* issuesPaneGridLayout = yyjson_mut_arr(doc);
                if (! issuesPaneGridLayout)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, fileOperations, "issuesPaneGridLayout", issuesPaneGridLayout);

                for (const auto& entry : settings.fileOperations->issuesPaneGridLayout)
                {
                    if (entry.columnId.empty())
                    {
                        continue;
                    }

                    yyjson_mut_val* obj = yyjson_mut_obj(doc);
                    if (! obj)
                    {
                        return E_OUTOFMEMORY;
                    }

                    yyjson_mut_val* columnId = nullptr;
                    if (const HRESULT columnHr = NewString(doc, entry.columnId, columnId); FAILED(columnHr))
                    {
                        return columnHr;
                    }
                    yyjson_mut_obj_add_val(doc, obj, "columnId", columnId);
                    yyjson_mut_obj_add_uint(doc, obj, "displayIndex", static_cast<uint64_t>(entry.displayIndex));
                    yyjson_mut_obj_add_real(doc, obj, "widthDip", static_cast<double>(entry.widthDip));
                    yyjson_mut_arr_add_val(issuesPaneGridLayout, obj);
                }
            }
        }
    }

    if (settings.compareDirectories)
    {
        const Common::Settings::CompareDirectoriesSettings defaults{};
        const auto& compare     = settings.compareDirectories.value();
        const bool wroteCompare = compare.compareSize != defaults.compareSize || compare.compareDateTime != defaults.compareDateTime ||
                                  compare.compareAttributes != defaults.compareAttributes || compare.compareContent != defaults.compareContent ||
                                  compare.compareSubdirectories != defaults.compareSubdirectories ||
                                  compare.compareSubdirectoryAttributes != defaults.compareSubdirectoryAttributes ||
                                  compare.selectSubdirsOnlyInOnePane != defaults.selectSubdirsOnlyInOnePane || compare.ignoreFiles != defaults.ignoreFiles ||
                                  compare.ignoreDirectories != defaults.ignoreDirectories || compare.keepIdenticalItems != defaults.keepIdenticalItems ||
                                  compare.showIdenticalItems != defaults.showIdenticalItems ||
                                  compare.contentCompareWorkerCount != defaults.contentCompareWorkerCount || ! compare.ignoreFilesPatterns.empty() ||
                                  ! compare.ignoreDirectoriesPatterns.empty();

        if (wroteCompare)
        {
            yyjson_mut_val* compareObj = yyjson_mut_obj(doc);
            if (! compareObj)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "compareDirectories", compareObj);

            if (compare.compareSize != defaults.compareSize)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "compareSize", compare.compareSize);
            }
            if (compare.compareDateTime != defaults.compareDateTime)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "compareDateTime", compare.compareDateTime);
            }
            if (compare.compareAttributes != defaults.compareAttributes)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "compareAttributes", compare.compareAttributes);
            }
            if (compare.compareContent != defaults.compareContent)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "compareContent", compare.compareContent);
            }
            if (compare.compareSubdirectories != defaults.compareSubdirectories)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "compareSubdirectories", compare.compareSubdirectories);
            }
            if (compare.compareSubdirectoryAttributes != defaults.compareSubdirectoryAttributes)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "compareSubdirectoryAttributes", compare.compareSubdirectoryAttributes);
            }
            if (compare.selectSubdirsOnlyInOnePane != defaults.selectSubdirsOnlyInOnePane)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "selectSubdirsOnlyInOnePane", compare.selectSubdirsOnlyInOnePane);
            }
            if (compare.ignoreFiles != defaults.ignoreFiles)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "ignoreFiles", compare.ignoreFiles);
            }
            if (! compare.ignoreFilesPatterns.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, compareObj, "ignoreFilesPatterns", compare.ignoreFilesPatterns); FAILED(hr))
                {
                    return hr;
                }
            }
            if (compare.ignoreDirectories != defaults.ignoreDirectories)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "ignoreDirectories", compare.ignoreDirectories);
            }
            if (! compare.ignoreDirectoriesPatterns.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, compareObj, "ignoreDirectoriesPatterns", compare.ignoreDirectoriesPatterns); FAILED(hr))
                {
                    return hr;
                }
            }
            if (compare.keepIdenticalItems != defaults.keepIdenticalItems)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "keepIdenticalItems", compare.keepIdenticalItems);
            }
            if (compare.showIdenticalItems != defaults.showIdenticalItems)
            {
                yyjson_mut_obj_add_bool(doc, compareObj, "showIdenticalItems", compare.showIdenticalItems);
            }
            if (compare.contentCompareWorkerCount != defaults.contentCompareWorkerCount)
            {
                yyjson_mut_obj_add_uint(doc, compareObj, "contentCompareWorkerCount", std::clamp(compare.contentCompareWorkerCount, 0u, 4u));
            }
        }
    }

    if (settings.hotPaths)
    {
        const auto& hp = settings.hotPaths.value();

        bool hasAnySlot = false;
        for (const auto& slot : hp.slots)
        {
            if (slot.has_value() && ! slot.value().path.empty())
            {
                hasAnySlot = true;
                break;
            }
        }

        if (hasAnySlot || hp.openPrefsOnAssign)
        {
            yyjson_mut_val* hotPathsObj = yyjson_mut_obj(doc);
            if (! hotPathsObj)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "hotPaths", hotPathsObj);

            if (hp.openPrefsOnAssign)
            {
                yyjson_mut_obj_add_bool(doc, hotPathsObj, "openPrefsOnAssign", hp.openPrefsOnAssign);
            }

            yyjson_mut_val* slotsArr = yyjson_mut_arr(doc);
            if (! slotsArr)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, hotPathsObj, "slots", slotsArr);

            for (const auto& slot : hp.slots)
            {
                if (! slot.has_value() || slot.value().path.empty())
                {
                    yyjson_mut_arr_add_null(doc, slotsArr);
                    continue;
                }

                const auto& slotValue = slot.value();

                yyjson_mut_val* slotObj = yyjson_mut_obj(doc);
                if (! slotObj)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_arr_add_val(slotsArr, slotObj);

                if (const HRESULT hr = AddStringObjectMember(doc, slotObj, "path", slotValue.path); FAILED(hr))
                {
                    return hr;
                }
                if (! slotValue.label.empty())
                {
                    if (const HRESULT hr = AddStringObjectMember(doc, slotObj, "label", slotValue.label); FAILED(hr))
                    {
                        return hr;
                    }
                }
                if (slotValue.showInMenu)
                {
                    yyjson_mut_obj_add_bool(doc, slotObj, "showInMenu", slotValue.showInMenu);
                }
            }
        }
    }

    if (settings.selectionMasks)
    {
        const auto& masks = settings.selectionMasks.value();

        const bool wroteMasks = ! masks.selectHistory.empty() || ! masks.unselectHistory.empty() || ! masks.filterHistory.empty();
        if (wroteMasks)
        {
            yyjson_mut_val* masksObj = yyjson_mut_obj(doc);
            if (! masksObj)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "selectionMasks", masksObj);

            constexpr size_t kMaxHistoryItems = 10u;
            auto writeHistory                 = [&](const char* key, const std::vector<std::wstring>& history) -> HRESULT
            {
                if (history.empty())
                {
                    return S_OK;
                }

                yyjson_mut_val* arr = yyjson_mut_arr(doc);
                if (! arr)
                {
                    return E_OUTOFMEMORY;
                }

                yyjson_mut_obj_add_val(doc, masksObj, key, arr);

                size_t added = 0;
                for (const auto& entry : history)
                {
                    if (entry.empty())
                    {
                        continue;
                    }

                    if (const HRESULT hr = AppendStringArrayValue(doc, arr, entry); FAILED(hr))
                    {
                        return hr;
                    }

                    ++added;
                    if (added >= kMaxHistoryItems)
                    {
                        break;
                    }
                }

                return S_OK;
            };

            if (const HRESULT hr = writeHistory("selectHistory", masks.selectHistory); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = writeHistory("unselectHistory", masks.unselectHistory); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = writeHistory("filterHistory", masks.filterHistory); FAILED(hr))
            {
                return hr;
            }
        }
    }

    if (settings.search)
    {
        Common::Settings::SearchDialogSettings search = settings.search.value();
        SanitizeSearchDialogSettings(search);

        const bool wroteSearch = ! search.recentRoots.empty() || ! search.recentNamePatterns.empty() || ! search.recentContentPatterns.empty() ||
                                 ! search.lastRoot.empty() || ! search.lastNamePattern.empty() || ! search.lastContentPattern.empty() || ! search.recursive ||
                                 ! search.includeFiles || search.includeDirectories || search.followSymlinks || search.matchCaseName ||
                                 search.matchCaseContent || ! search.preferIndex || search.wantSnippets ||
                                 search.nameMode != Common::Settings::SearchNameMode::Wildcard ||
                                 search.contentMode != Common::Settings::SearchContentMode::Disabled || search.maxResults != 0u;
        if (wroteSearch)
        {
            yyjson_mut_val* searchObj = yyjson_mut_obj(doc);
            if (! searchObj)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "search", searchObj);

            auto writeHistory = [&](const char* key, const std::vector<std::wstring>& history) -> HRESULT
            {
                if (history.empty())
                {
                    return S_OK;
                }

                yyjson_mut_val* arr = yyjson_mut_arr(doc);
                if (! arr)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, searchObj, key, arr);

                size_t added = 0;
                for (const auto& entry : history)
                {
                    if (entry.empty())
                    {
                        continue;
                    }

                    if (const HRESULT hr = AppendStringArrayValue(doc, arr, entry); FAILED(hr))
                    {
                        return hr;
                    }
                    ++added;
                    if (added >= kMaxSearchHistoryItems)
                    {
                        break;
                    }
                }

                return S_OK;
            };

            if (const HRESULT hr = writeHistory("recentRoots", search.recentRoots); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = writeHistory("recentNamePatterns", search.recentNamePatterns); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = writeHistory("recentContentPatterns", search.recentContentPatterns); FAILED(hr))
            {
                return hr;
            }

            if (! search.lastRoot.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, searchObj, "lastRoot", search.lastRoot); FAILED(hr))
                {
                    return hr;
                }
            }
            if (! search.lastNamePattern.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, searchObj, "lastNamePattern", search.lastNamePattern); FAILED(hr))
                {
                    return hr;
                }
            }
            if (! search.lastContentPattern.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, searchObj, "lastContentPattern", search.lastContentPattern); FAILED(hr))
                {
                    return hr;
                }
            }

            yyjson_mut_obj_add_bool(doc, searchObj, "recursive", search.recursive ? 1 : 0);
            yyjson_mut_obj_add_bool(doc, searchObj, "includeFiles", search.includeFiles ? 1 : 0);
            yyjson_mut_obj_add_bool(doc, searchObj, "includeDirectories", search.includeDirectories ? 1 : 0);
            yyjson_mut_obj_add_bool(doc, searchObj, "followSymlinks", search.followSymlinks ? 1 : 0);
            yyjson_mut_obj_add_bool(doc, searchObj, "matchCaseName", search.matchCaseName ? 1 : 0);
            yyjson_mut_obj_add_bool(doc, searchObj, "matchCaseContent", search.matchCaseContent ? 1 : 0);
            yyjson_mut_obj_add_bool(doc, searchObj, "preferIndex", search.preferIndex ? 1 : 0);
            yyjson_mut_obj_add_bool(doc, searchObj, "wantSnippets", search.wantSnippets ? 1 : 0);
            yyjson_mut_obj_add_str(doc, searchObj, "nameMode", SearchNameModeToString(search.nameMode));
            yyjson_mut_obj_add_str(doc, searchObj, "contentMode", SearchContentModeToString(search.contentMode));
            yyjson_mut_obj_add_uint(doc, searchObj, "maxResults", search.maxResults);
            if (! search.sortColumnId.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, searchObj, "sortColumnId", search.sortColumnId); FAILED(hr))
                {
                    return hr;
                }
                yyjson_mut_obj_add_bool(doc, searchObj, "sortDescending", search.sortDescending);
            }
            if (! search.resultsGridLayout.empty())
            {
                yyjson_mut_val* layoutArr = yyjson_mut_arr(doc);
                if (! layoutArr)
                {
                    return E_OUTOFMEMORY;
                }

                for (const auto& entry : search.resultsGridLayout)
                {
                    if (entry.columnId.empty())
                    {
                        continue;
                    }

                    yyjson_mut_val* layoutObj = yyjson_mut_obj(doc);
                    if (! layoutObj)
                    {
                        return E_OUTOFMEMORY;
                    }

                    if (const HRESULT hr = AddStringObjectMember(doc, layoutObj, "columnId", entry.columnId); FAILED(hr))
                    {
                        return hr;
                    }
                    yyjson_mut_obj_add_uint(doc, layoutObj, "displayIndex", entry.displayIndex);
                    yyjson_mut_obj_add_real(doc, layoutObj, "widthDip", entry.widthDip);
                    yyjson_mut_arr_add_val(layoutArr, layoutObj);
                }

                yyjson_mut_obj_add_val(doc, searchObj, "resultsGridLayout", layoutArr);
            }
        }
    }

    if (settings.batchRename)
    {
        Common::Settings::BatchRenameSettings batchRename = settings.batchRename.value();
        SanitizeBatchRenameSettings(batchRename);

        const Common::Settings::BatchRenameSettings defaults{};
        const bool wroteBatchRename = ! batchRename.lastRoot.empty() || ! batchRename.recentMasks.empty() || ! batchRename.recentNameTemplates.empty() ||
                                      ! batchRename.recentSearchPatterns.empty() || ! batchRename.recentReplacePatterns.empty() ||
                                      batchRename.includeSubdirectories != defaults.includeSubdirectories ||
                                      batchRename.includeFiles != defaults.includeFiles || batchRename.includeFolders != defaults.includeFolders ||
                                      batchRename.regexEnabled != defaults.regexEnabled || batchRename.caseSensitive != defaults.caseSensitive ||
                                      batchRename.wholeWords != defaults.wholeWords || batchRename.replaceOnce != defaults.replaceOnce ||
                                      batchRename.excludeExtension != defaults.excludeExtension || batchRename.flattenSeparator != defaults.flattenSeparator ||
                                      batchRename.fileNameCaseStyle != defaults.fileNameCaseStyle ||
                                      batchRename.extensionCaseStyle != defaults.extensionCaseStyle || ! batchRename.previewSortColumnId.empty() ||
                                      batchRename.previewSortDescending != defaults.previewSortDescending || ! batchRename.previewGridLayout.empty();
        if (wroteBatchRename)
        {
            yyjson_mut_val* batchRenameObj = yyjson_mut_obj(doc);
            if (! batchRenameObj)
            {
                return E_OUTOFMEMORY;
            }
            yyjson_mut_obj_add_val(doc, root, "batchRename", batchRenameObj);

            auto writeHistory = [&](const char* key, const std::vector<std::wstring>& history) -> HRESULT
            {
                if (history.empty())
                {
                    return S_OK;
                }

                yyjson_mut_val* arr = yyjson_mut_arr(doc);
                if (! arr)
                {
                    return E_OUTOFMEMORY;
                }
                yyjson_mut_obj_add_val(doc, batchRenameObj, key, arr);

                size_t added = 0;
                for (const auto& entry : history)
                {
                    if (entry.empty())
                    {
                        continue;
                    }

                    if (const HRESULT hr = AppendStringArrayValue(doc, arr, entry); FAILED(hr))
                    {
                        return hr;
                    }
                    ++added;
                    if (added >= kMaxBatchRenameHistoryItems)
                    {
                        break;
                    }
                }

                return S_OK;
            };

            if (! batchRename.lastRoot.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, batchRenameObj, "lastRoot", batchRename.lastRoot); FAILED(hr))
                {
                    return hr;
                }
            }
            if (const HRESULT hr = writeHistory("recentMasks", batchRename.recentMasks); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = writeHistory("recentNameTemplates", batchRename.recentNameTemplates); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = writeHistory("recentSearchPatterns", batchRename.recentSearchPatterns); FAILED(hr))
            {
                return hr;
            }
            if (const HRESULT hr = writeHistory("recentReplacePatterns", batchRename.recentReplacePatterns); FAILED(hr))
            {
                return hr;
            }

            yyjson_mut_obj_add_bool(doc, batchRenameObj, "includeSubdirectories", batchRename.includeSubdirectories);
            yyjson_mut_obj_add_bool(doc, batchRenameObj, "includeFiles", batchRename.includeFiles);
            yyjson_mut_obj_add_bool(doc, batchRenameObj, "includeFolders", batchRename.includeFolders);
            yyjson_mut_obj_add_bool(doc, batchRenameObj, "regexEnabled", batchRename.regexEnabled);
            yyjson_mut_obj_add_bool(doc, batchRenameObj, "caseSensitive", batchRename.caseSensitive);
            yyjson_mut_obj_add_bool(doc, batchRenameObj, "wholeWords", batchRename.wholeWords);
            yyjson_mut_obj_add_bool(doc, batchRenameObj, "replaceOnce", batchRename.replaceOnce);
            yyjson_mut_obj_add_bool(doc, batchRenameObj, "excludeExtension", batchRename.excludeExtension);
            if (const HRESULT hr = AddStringObjectMember(doc, batchRenameObj, "flattenSeparator", batchRename.flattenSeparator); FAILED(hr))
            {
                return hr;
            }
            yyjson_mut_obj_add_str(doc, batchRenameObj, "fileNameCaseStyle", BatchRenameCaseStyleToString(batchRename.fileNameCaseStyle));
            yyjson_mut_obj_add_str(doc, batchRenameObj, "extensionCaseStyle", BatchRenameCaseStyleToString(batchRename.extensionCaseStyle));

            if (! batchRename.previewSortColumnId.empty())
            {
                if (const HRESULT hr = AddStringObjectMember(doc, batchRenameObj, "previewSortColumnId", batchRename.previewSortColumnId); FAILED(hr))
                {
                    return hr;
                }
            }
            yyjson_mut_obj_add_bool(doc, batchRenameObj, "previewSortDescending", batchRename.previewSortDescending);

            if (! batchRename.previewGridLayout.empty())
            {
                yyjson_mut_val* layoutArr = yyjson_mut_arr(doc);
                if (! layoutArr)
                {
                    return E_OUTOFMEMORY;
                }

                for (const auto& entry : batchRename.previewGridLayout)
                {
                    if (entry.columnId.empty())
                    {
                        continue;
                    }

                    yyjson_mut_val* layoutObj = yyjson_mut_obj(doc);
                    if (! layoutObj)
                    {
                        return E_OUTOFMEMORY;
                    }

                    if (const HRESULT hr = AddStringObjectMember(doc, layoutObj, "columnId", entry.columnId); FAILED(hr))
                    {
                        return hr;
                    }
                    yyjson_mut_obj_add_uint(doc, layoutObj, "displayIndex", entry.displayIndex);
                    yyjson_mut_obj_add_real(doc, layoutObj, "widthDip", entry.widthDip);
                    yyjson_mut_arr_add_val(layoutArr, layoutObj);
                }

                yyjson_mut_obj_add_val(doc, batchRenameObj, "previewGridLayout", layoutArr);
            }
        }
    }

    if (const HRESULT opaqueHr = AppendOpaqueTopLevelMembers(doc, root, settings); FAILED(opaqueHr))
    {
        return opaqueHr;
    }

    yyjson_write_err writeErr{};
    size_t jsonLen                = 0;
    const yyjson_write_flag flags = YYJSON_WRITE_PRETTY_TWO_SPACES | YYJSON_WRITE_NEWLINE_AT_END;
    char* json                    = yyjson_mut_write_opts(doc, flags, nullptr, &jsonLen, &writeErr);
    if (! json)
    {
        Debug::Error(L"Failed to serialize settings to JSON: code: {}", writeErr.code);
        return E_FAIL;
    }

    auto freeJson = wil::scope_exit([&] { free(json); });

    std::string output;
    output.reserve(3u + jsonLen);
    output.push_back(static_cast<char>(0xEF));
    output.push_back(static_cast<char>(0xBB));
    output.push_back(static_cast<char>(0xBF));
    output.append(json, jsonLen);

    settings.persistence.lastRetainedBackupPath.clear();
    settings.persistence.lastRetainedBackupPublished = false;

    SettingsFileStamp committedStamp{};
    std::filesystem::path retainedBackup;
    const HRESULT writeHr = WriteFileBytesAtomic(settingsPath, output, &settings.persistence.expectedFileStamp, &committedStamp, &retainedBackup);
    if (! retainedBackup.empty())
    {
        settings.persistence.lastRetainedBackupPath      = std::move(retainedBackup);
        settings.persistence.lastRetainedBackupPublished = SUCCEEDED(writeHr);
    }
    if (FAILED(writeHr))
    {
        return writeHr;
    }
    settings.persistence.expectedFileStamp = committedStamp;
    if (writtenStamp)
    {
        *writtenStamp = committedStamp;
    }

    if (const std::string_view baseSchema = GetSettingsStoreSchemaJsonUtf8(); writeBaseSchema && ! baseSchema.empty())
    {
        const HRESULT schemaHr = SaveSettingsSchema(appId, baseSchema);
        if (FAILED(schemaHr))
        {
            Debug::Warning(L"Failed to write settings schema file (hr=0x{:08X}) for appId={}", static_cast<unsigned long>(schemaHr), appId);
        }
    }

    return S_OK;
}

HRESULT SaveSettings(std::wstring_view appId, Settings& settings) noexcept
{
    return SaveSettingsImpl(appId, settings, true);
}

HRESULT SaveSettings(std::wstring_view appId, const Settings& settings) noexcept
{
    Settings oneShot = settings;
    return SaveSettingsImpl(appId, oneShot, true);
}

HRESULT SaveSettingsValuesOnly(std::wstring_view appId, Settings& settings) noexcept
{
    return SaveSettingsImpl(appId, settings, false);
}

HRESULT SaveSettingsValuesOnlyWithStamp(std::wstring_view appId, Settings& settings, SettingsFileStamp& writtenStamp) noexcept
{
    return SaveSettingsImpl(appId, settings, false, &writtenStamp);
}

HRESULT SaveSettingsSchema(std::wstring_view appId, std::string_view schemaJsonUtf8) noexcept
{
    const std::filesystem::path schemaPath = GetSettingsSchemaPath(appId);
    if (schemaPath.empty())
    {
        return E_FAIL;
    }

    return WriteFileBytesAtomic(schemaPath, schemaJsonUtf8);
}

HRESULT ParseJsonValue(std::string_view jsonText, JsonValue& out) noexcept
{
    out.value = std::monostate{};

    if (jsonText.empty())
    {
        return S_OK;
    }

    std::string mutableJson;
    mutableJson.assign(jsonText.data(), jsonText.size());

    yyjson_read_err err{};
    yyjson_doc* doc = yyjson_read_opts(mutableJson.data(), mutableJson.size(), YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM, nullptr, &err);
    if (! doc)
    {
        if (err.code == YYJSON_READ_ERROR_MEMORY_ALLOCATION)
        {
            return E_OUTOFMEMORY;
        }
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    auto freeDoc = wil::scope_exit([&] { yyjson_doc_free(doc); });

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    return ConvertYyjsonToJsonValue(root, out);
}

const JsonValue* FindMember(const JsonValue& value, std::string_view key) noexcept
{
    const auto* object = std::get_if<JsonValue::ObjectPtr>(&value.value);
    if (! object || ! *object)
    {
        return nullptr;
    }

    for (const auto& [memberKey, memberValue] : (*object)->members)
    {
        if (memberKey == key)
        {
            return &memberValue;
        }
    }
    return nullptr;
}

std::optional<std::string> GetString(const JsonValue& value, std::string_view key) noexcept
{
    const JsonValue* member = FindMember(value, key);
    if (! member)
    {
        return std::nullopt;
    }
    if (const auto* text = std::get_if<std::string>(&member->value))
    {
        return *text;
    }
    return std::nullopt;
}

std::optional<std::wstring> GetWString(const JsonValue& value, std::string_view key) noexcept
{
    const std::optional<std::string> text = GetString(value, key);
    if (! text.has_value())
    {
        return std::nullopt;
    }
    return Common::Strings::TryUtf16FromUtf8Strict(text.value());
}

std::optional<bool> GetBool(const JsonValue& value, std::string_view key) noexcept
{
    const JsonValue* member = FindMember(value, key);
    if (! member)
    {
        return std::nullopt;
    }
    if (const auto* flag = std::get_if<bool>(&member->value))
    {
        return *flag;
    }
    return std::nullopt;
}

std::optional<uint32_t> GetUInt32(const JsonValue& value, std::string_view key) noexcept
{
    const JsonValue* member = FindMember(value, key);
    if (! member)
    {
        return std::nullopt;
    }
    if (const auto* unsignedValue = std::get_if<uint64_t>(&member->value))
    {
        return *unsignedValue <= (std::numeric_limits<uint32_t>::max)() ? std::make_optional(static_cast<uint32_t>(*unsignedValue)) : std::nullopt;
    }
    if (const auto* signedValue = std::get_if<int64_t>(&member->value))
    {
        return *signedValue >= 0 && *signedValue <= static_cast<int64_t>((std::numeric_limits<uint32_t>::max)())
                   ? std::make_optional(static_cast<uint32_t>(*signedValue))
                   : std::nullopt;
    }
    return std::nullopt;
}

const JsonArray* GetArray(const JsonValue& value, std::string_view key) noexcept
{
    const JsonValue* member = FindMember(value, key);
    if (! member)
    {
        return nullptr;
    }
    const auto* array = std::get_if<JsonValue::ArrayPtr>(&member->value);
    return array && *array ? array->get() : nullptr;
}

HRESULT SerializeJsonValue(const JsonValue& value, std::string& outJsonText) noexcept
{
    outJsonText.clear();

    yyjson_mut_doc* doc = yyjson_mut_doc_new(nullptr);
    if (! doc)
    {
        return E_OUTOFMEMORY;
    }

    auto freeDoc = wil::scope_exit([&] { yyjson_mut_doc_free(doc); });

    HRESULT rootHr       = S_OK;
    yyjson_mut_val* root = NewYyjsonFromJsonValue(doc, value, rootHr);
    if (! root)
    {
        return FAILED(rootHr) ? rootHr : E_OUTOFMEMORY;
    }
    yyjson_mut_doc_set_root(doc, root);

    yyjson_write_err writeErr{};
    size_t jsonLen = 0;
    char* json     = yyjson_mut_write_opts(doc, YYJSON_WRITE_NOFLAG, nullptr, &jsonLen, &writeErr);
    if (! json)
    {
        if (writeErr.code == YYJSON_WRITE_ERROR_MEMORY_ALLOCATION)
        {
            return E_OUTOFMEMORY;
        }
        return E_FAIL;
    }

    auto freeJson = wil::scope_exit([&] { free(json); });

    outJsonText.assign(json, jsonLen);
    return S_OK;
}

HRESULT LoadThemeDefinitionsFromDirectory(const std::filesystem::path& directory, std::vector<ThemeDefinition>& out) noexcept
{
    out.clear();

    if (directory.empty())
    {
        Debug::Error(L"Themes folder is empty {}", directory.c_str());
        return S_FALSE;
    }

    std::error_code ec;
    const bool exists = std::filesystem::exists(directory, ec);
    if (ec || ! exists)
    {
        Debug::Error(L"Themes folder does not exist {}", directory.c_str());
        return S_FALSE;
    }

    const bool isDir = std::filesystem::is_directory(directory, ec);
    if (ec || ! isDir)
    {
        Debug::Error(L"Themes folder is not a directory {}", directory.c_str());
        return S_FALSE;
    }

    std::vector<std::filesystem::path> paths;
    std::filesystem::directory_iterator it(directory, ec);
    if (ec)
    {
        Debug::Error(L"Failed to iterate themes folder {}", directory.c_str());
        return S_FALSE;
    }

    const auto isThemeFile = [](const std::filesystem::path& path) noexcept
    {
        const std::wstring fileName        = path.filename().wstring();
        constexpr std::wstring_view suffix = L".theme.json5";
        if (fileName.size() < suffix.size())
        {
            Debug::Error(L"Invalid theme file name {}", fileName.c_str());
            return false;
        }

        const size_t offset = fileName.size() - suffix.size();
        for (size_t index = 0; index < suffix.size(); ++index)
        {
            wchar_t fileChar   = fileName[offset + index];
            wchar_t suffixChar = suffix[index];

            if (fileChar >= L'A' && fileChar <= L'Z')
            {
                fileChar = static_cast<wchar_t>((fileChar - L'A') + L'a');
            }
            if (suffixChar >= L'A' && suffixChar <= L'Z')
            {
                suffixChar = static_cast<wchar_t>((suffixChar - L'A') + L'a');
            }

            if (fileChar != suffixChar)
            {
                return false;
            }
        }

        return true;
    };

    for (std::filesystem::directory_iterator end; it != end; it.increment(ec))
    {
        if (ec)
        {
            break;
        }

        const std::filesystem::directory_entry& entry = *it;

        const bool isFile = entry.is_regular_file(ec);
        if (ec || ! isFile)
        {
            ec.clear();
            continue;
        }

        if (! isThemeFile(entry.path()))
        {
            continue;
        }

        paths.push_back(entry.path());
    }

    if (paths.empty())
    {
        return S_FALSE;
    }

    std::sort(paths.begin(),
              paths.end(),
              [](const std::filesystem::path& left, const std::filesystem::path& right) noexcept
    {
        const std::wstring leftText  = left.filename().wstring();
        const std::wstring rightText = right.filename().wstring();
        return CompareStringOrdinal(leftText.c_str(), -1, rightText.c_str(), -1, TRUE) == CSTR_LESS_THAN;
    });

    for (const auto& path : paths)
    {
        std::string bytes;
        const HRESULT readHr = ReadFileBytes(path, bytes);
        if (FAILED(readHr))
        {
            Debug::Error(L"Failed to read theme file {}", path.c_str());
            continue;
        }

        ThemeDefinition def;
        ThemeDefinitionIoError parseError = ThemeDefinitionIoError::None;
        std::wstring parseMessage;
        if (FAILED(ParseThemeDefinitionJson5(bytes, def, &parseError, &parseMessage)))
        {
            if (! parseMessage.empty())
            {
                Debug::Error(L"Invalid theme definition in file {}: {}", path.c_str(), parseMessage.c_str());
            }
            else
            {
                Debug::Error(L"Invalid theme definition in file {} error={}", path.c_str(), static_cast<int>(parseError));
            }
            continue;
        }

        const auto duplicate = std::find_if(out.begin(), out.end(), [&](const ThemeDefinition& existing) { return existing.id == def.id; });
        if (duplicate != out.end())
        {
            Debug::Error(L"Duplicate theme ID '{}' in file {}", def.id.c_str(), path.c_str());
            continue;
        }

        out.push_back(std::move(def));
    }

    return out.empty() ? S_FALSE : S_OK;
}

WindowPlacement NormalizeWindowPlacement(const WindowPlacement& saved, unsigned int currentDpi) noexcept
{
    WindowPlacement result = saved;

    int width  = result.bounds.width;
    int height = result.bounds.height;

    if (width < 1)
    {
        width = 1;
    }
    if (height < 1)
    {
        height = 1;
    }

    if (result.dpi && *result.dpi > 0 && currentDpi > 0 && *result.dpi != currentDpi)
    {
        const double scale = static_cast<double>(currentDpi) / static_cast<double>(*result.dpi);
        width              = std::max(1, static_cast<int>(std::lround(static_cast<double>(width) * scale)));
        height             = std::max(1, static_cast<int>(std::lround(static_cast<double>(height) * scale)));
    }

    RECT desired{};
    desired.left   = result.bounds.x;
    desired.top    = result.bounds.y;
    desired.right  = desired.left + width;
    desired.bottom = desired.top + height;

    struct WorkArea
    {
        RECT work{};
        bool primary = false;
        std::wstring deviceName;
    };

    std::vector<WorkArea> workAreas;

    const auto enumProc = [](HMONITOR hMonitor, [[maybe_unused]] HDC, [[maybe_unused]] LPRECT, LPARAM param) noexcept -> BOOL
    {
        auto& areas = *reinterpret_cast<std::vector<WorkArea>*>(param);
        MONITORINFOEXW mi{};
        mi.cbSize = sizeof(mi);
        if (GetMonitorInfoW(hMonitor, &mi))
        {
            WorkArea area{};
            area.work       = mi.rcWork;
            area.primary    = (mi.dwFlags & MONITORINFOF_PRIMARY) != 0;
            area.deviceName = mi.szDevice;
            areas.push_back(area);
        }
        return TRUE;
    };

    EnumDisplayMonitors(nullptr, nullptr, enumProc, reinterpret_cast<LPARAM>(&workAreas));
    if (workAreas.empty())
    {
        result.bounds.width  = width;
        result.bounds.height = height;
        return result;
    }

    auto contains = [](const RECT& outer, const RECT& inner) noexcept
    { return inner.left >= outer.left && inner.top >= outer.top && inner.right <= outer.right && inner.bottom <= outer.bottom; };

    std::optional<size_t> preferredMonitor;
    if (! result.monitorDeviceName.empty())
    {
        for (size_t index = 0u; index < workAreas.size(); ++index)
        {
            if (CompareStringOrdinal(result.monitorDeviceName.c_str(), -1, workAreas[index].deviceName.c_str(), -1, TRUE) == CSTR_EQUAL)
            {
                preferredMonitor = index;
                break;
            }
        }
    }

    for (size_t index = 0u; index < workAreas.size(); ++index)
    {
        if (contains(workAreas[index].work, desired) && (! preferredMonitor.has_value() || preferredMonitor.value() == index))
        {
            result.bounds.width      = width;
            result.bounds.height     = height;
            result.monitorDeviceName = workAreas[index].deviceName;
            return result;
        }
    }

    size_t bestIndex     = preferredMonitor.value_or(0u);
    uint64_t bestArea    = 0;
    bool anyIntersection = false;

    for (size_t i = 0; i < workAreas.size(); ++i)
    {
        RECT inter{};
        if (! IntersectRect(&inter, &desired, &workAreas[i].work))
        {
            continue;
        }

        anyIntersection     = true;
        const uint64_t w    = static_cast<uint64_t>(std::max(0L, inter.right - inter.left));
        const uint64_t h    = static_cast<uint64_t>(std::max(0L, inter.bottom - inter.top));
        const uint64_t area = w * h;
        if (area > bestArea)
        {
            bestArea  = area;
            bestIndex = i;
        }
    }

    if (preferredMonitor.has_value())
    {
        bestIndex = preferredMonitor.value();
    }
    else if (! anyIntersection)
    {
        for (size_t i = 0; i < workAreas.size(); ++i)
        {
            if (workAreas[i].primary)
            {
                bestIndex = i;
                break;
            }
        }
    }

    const RECT work      = workAreas[bestIndex].work;
    const int workWidth  = std::max(1L, work.right - work.left);
    const int workHeight = std::max(1L, work.bottom - work.top);

    width  = std::clamp(width, 1, workWidth);
    height = std::clamp(height, 1, workHeight);

    const LONG maxX = work.right - width;
    const LONG maxY = work.bottom - height;

    const LONG x = std::clamp(desired.left, work.left, maxX);
    const LONG y = std::clamp(desired.top, work.top, maxY);

    result.bounds.x          = x;
    result.bounds.y          = y;
    result.bounds.width      = width;
    result.bounds.height     = height;
    result.monitorDeviceName = workAreas[bestIndex].deviceName;

    return result;
}

} // namespace Common::Settings
