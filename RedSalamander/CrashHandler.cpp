#include "CrashHandler.h"

#include "Framework.h"

#include <algorithm>
#include <atomic>
#include <csignal>
#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <cwchar>
#include <exception>
#include <intrin.h>
#include <iterator>
#include <limits>
#include <new>
#include <string_view>
#include <utility>
#include <vector>

#include <dbghelp.h>

#pragma warning(push)
#pragma warning(disable : 4625 4626 5026 5027 4514 28182)
#include <wil/resource.h>
#pragma warning(pop)

#include "AppDataPaths.h"
#include "PathUtils.h"

#pragma comment(lib, "Dbghelp.lib")

namespace CrashHandler
{
namespace
{
constexpr wchar_t kCompanyDirName[]             = L"RedSalamander";
constexpr wchar_t kCrashDirName[]               = L"Crashes";
constexpr wchar_t kMarkerFileName[]             = L"last_crash.txt";
constexpr std::wstring_view kOwnedDumpPrefix    = L"RedSalamander-report-v1-";
constexpr std::wstring_view kOwnedFailureSuffix = L".failure.txt";
constexpr std::wstring_view kStagedMarkerPrefix = L"pending-";
constexpr std::wstring_view kStagedMarkerSuffix = L".tmp";
constexpr size_t kKeepNewestReports             = 10;
constexpr size_t kDumpTimeDigits                = 20;
constexpr size_t kPathCapacity                  = 32768;
constexpr size_t kCrashNameCapacity             = 96;
constexpr ULONG kCrashStackGuaranteeBytes       = 32768u;

constexpr DWORD kTerminateCode        = 0xE000CAF1u;
constexpr DWORD kPureCallCode         = 0xE000CAF2u;
constexpr DWORD kInvalidParameterCode = 0xE000CAF3u;
constexpr DWORD kAbortCode            = 0xE000CAF4u;

std::atomic<bool> g_installed{false};
std::vector<wil::unique_hfile> g_crashDirectoryAnchors;
wil::unique_handle g_dumpFinished;
wil::unique_handle g_probePeer;
volatile LONG g_dumpThread = 0;
std::atomic<DWORD> g_exitCode{0};
#ifdef ENABLE_TESTS
std::atomic<bool> g_forceDumpWriteFailureForTest{false};
#endif
wchar_t g_directory[kPathCapacity]{};
wchar_t g_markerPath[kPathCapacity]{};
wchar_t g_dumpPath[kPathCapacity]{};
wchar_t g_stagedMarkerPath[kPathCapacity]{};
wchar_t g_failureReceiptPath[kPathCapacity]{};
char g_failureReceiptBody[512]{};
alignas(FILE_RENAME_INFO) std::byte g_markerRename[offsetof(FILE_RENAME_INFO, FileName) + kPathCapacity * sizeof(wchar_t)]{};

struct BoundedWideWriter final
{
    wchar_t* buffer = nullptr;
    size_t capacity = 0;
    size_t length   = 0;

    void Begin(wchar_t* outBuffer, size_t outCapacity) noexcept
    {
        buffer   = outBuffer;
        capacity = outCapacity;
        length   = 0;
        if (buffer && capacity > 0u)
        {
            buffer[0] = L'\0';
        }
    }

    [[nodiscard]] bool AppendChar(wchar_t ch) noexcept
    {
        if (! buffer || length >= capacity || 1u >= capacity - length)
        {
            return false;
        }
        buffer[length++] = ch;
        buffer[length]   = L'\0';
        return true;
    }

    [[nodiscard]] bool Append(std::wstring_view text) noexcept
    {
        if (! buffer || length >= capacity || text.size() >= capacity - length)
        {
            return false;
        }
        if (! text.empty())
        {
            std::memcpy(buffer + length, text.data(), text.size() * sizeof(wchar_t));
            length += text.size();
        }
        buffer[length] = L'\0';
        return true;
    }

    [[nodiscard]] bool AppendUInt64(unsigned long long value, size_t minDigits = 1u) noexcept
    {
        wchar_t digits[32]{};
        size_t count = 0u;
        do
        {
            digits[count++] = static_cast<wchar_t>(L'0' + (value % 10u));
            value /= 10u;
        } while (value != 0u);
        while (count < minDigits && count < std::size(digits))
        {
            digits[count++] = L'0';
        }
        if (! buffer || length >= capacity || count >= capacity - length)
        {
            return false;
        }
        while (count > 0u)
        {
            buffer[length++] = digits[--count];
        }
        buffer[length] = L'\0';
        return true;
    }
};

struct BoundedAsciiWriter final
{
    char* buffer    = nullptr;
    size_t capacity = 0;
    size_t length   = 0;

    void Begin(char* outBuffer, size_t outCapacity) noexcept
    {
        buffer   = outBuffer;
        capacity = outCapacity;
        length   = 0;
        if (buffer && capacity > 0u)
        {
            buffer[0] = '\0';
        }
    }

    [[nodiscard]] bool Append(std::string_view text) noexcept
    {
        if (! buffer || length >= capacity || text.size() >= capacity - length)
        {
            return false;
        }
        if (! text.empty())
        {
            std::memcpy(buffer + length, text.data(), text.size());
            length += text.size();
        }
        buffer[length] = '\0';
        return true;
    }

    [[nodiscard]] bool AppendUInt64(unsigned long long value, size_t minDigits = 1u) noexcept
    {
        char digits[32]{};
        size_t count = 0u;
        do
        {
            digits[count++] = static_cast<char>('0' + (value % 10u));
            value /= 10u;
        } while (value != 0u);
        while (count < minDigits && count < std::size(digits))
        {
            digits[count++] = '0';
        }
        if (! buffer || length >= capacity || count >= capacity - length)
        {
            return false;
        }
        while (count > 0u)
        {
            buffer[length++] = digits[--count];
        }
        buffer[length] = '\0';
        return true;
    }

    [[nodiscard]] bool AppendHex(unsigned long long value, size_t width) noexcept
    {
        static constexpr char kHexDigits[] = "0123456789ABCDEF";
        if (! Append("0x"))
        {
            return false;
        }
        char digits[32]{};
        size_t count = 0u;
        do
        {
            digits[count++] = kHexDigits[value & 0xFu];
            value >>= 4u;
        } while (value != 0u);
        while (count < width && count < std::size(digits))
        {
            digits[count++] = '0';
        }
        if (! buffer || length >= capacity || count >= capacity - length)
        {
            return false;
        }
        while (count > 0u)
        {
            buffer[length++] = digits[--count];
        }
        buffer[length] = '\0';
        return true;
    }
};

void ReserveCrashStack() noexcept
{
    ULONG bytes = kCrashStackGuaranteeBytes;
    static_cast<void>(SetThreadStackGuarantee(&bytes));
}

[[nodiscard]] std::wstring_view StripExtendedDrivePrefix(std::wstring_view path) noexcept
{
    constexpr std::wstring_view kExtendedPrefix = LR"(\\?\)";
    constexpr std::wstring_view kExtendedUnc    = LR"(\\?\UNC\)";
    if (path.starts_with(kExtendedPrefix) && ! path.starts_with(kExtendedUnc) && path.size() >= 6u && path[5] == L':')
    {
        path.remove_prefix(kExtendedPrefix.size());
    }
    return path;
}

[[nodiscard]] std::filesystem::path DefaultDirectory()
{
    const auto base = AppDataPaths::GetLocalAppDataPath();
    return base.empty() ? std::filesystem::path{} : base / kCompanyDirName / kCrashDirName;
}

[[nodiscard]] std::vector<wil::unique_hfile> PinLocalDirectory(const std::filesystem::path& directory, bool createProductDirectories)
{
    const std::filesystem::path localDirectory(StripExtendedDrivePrefix(directory.native()));
    const auto rootName = localDirectory.root_name().native();
    const auto root     = localDirectory.root_path();
    if (! localDirectory.is_absolute() || rootName.size() != 2 || rootName[1] != L':' || GetDriveTypeW(root.c_str()) != DRIVE_FIXED)
        return {};

    // Pin each component without sharing delete. The writer can then use fixed paths without following reparses.
    auto entered                = root;
    const auto productDirectory = localDirectory.parent_path();
    std::vector<wil::unique_hfile> anchors;
    for (const auto& component : localDirectory.relative_path())
    {
        if (component.empty() || component == L"." || component == L"..")
            return {};
        entered /= component;
        const std::wstring extendedEntered = Common::Paths::ToExtendedWin32Path(entered.native());
        const auto open                    = [&]() noexcept
        {
            return CreateFileW(extendedEntered.c_str(),
                               FILE_LIST_DIRECTORY,
                               FILE_SHARE_READ | FILE_SHARE_WRITE,
                               nullptr,
                               OPEN_EXISTING,
                               FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT,
                               nullptr);
        };
        wil::unique_hfile folder(open());
        const DWORD openError = folder ? ERROR_SUCCESS : GetLastError();
        if (createProductDirectories && (entered == productDirectory || entered == localDirectory) &&
            (openError == ERROR_FILE_NOT_FOUND || openError == ERROR_PATH_NOT_FOUND))
        {
            if (! CreateDirectoryW(extendedEntered.c_str(), nullptr) && GetLastError() != ERROR_ALREADY_EXISTS)
                return {};
            folder.reset(open());
        }
        BY_HANDLE_FILE_INFORMATION info{};
        if (! folder || ! GetFileInformationByHandle(folder.get(), &info) ||
            (info.dwFileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != FILE_ATTRIBUTE_DIRECTORY)
            return {};
        anchors.push_back(std::move(folder));
    }
    return anchors;
}

[[nodiscard]] unsigned long long CrashTimestamp() noexcept
{
    FILETIME time{};
    GetSystemTimePreciseAsFileTime(&time);
    return (static_cast<unsigned long long>(time.dwHighDateTime) << 32u) | time.dwLowDateTime;
}

[[nodiscard]] bool AppendDirectorySeparator(BoundedWideWriter& writer, std::wstring_view directory) noexcept
{
    if (! writer.Append(directory))
    {
        return false;
    }
    if (! directory.empty() && directory.back() != L'\\' && ! writer.AppendChar(L'\\'))
    {
        return false;
    }
    return true;
}

[[nodiscard]] bool FormatReportPathWithExtension(
    const wchar_t* directory, wchar_t* output, size_t capacity, unsigned long long timestamp, std::wstring_view extension) noexcept
{
    BoundedWideWriter writer;
    writer.Begin(output, capacity);
    return directory != nullptr && AppendDirectorySeparator(writer, directory) && writer.Append(kOwnedDumpPrefix) &&
           writer.AppendUInt64(timestamp, kDumpTimeDigits) && writer.Append(L"-p") && writer.AppendUInt64(GetCurrentProcessId()) && writer.Append(extension);
}

[[nodiscard]] bool FormatDumpPath(const wchar_t* directory, wchar_t* output, size_t capacity, unsigned long long timestamp) noexcept
{
    return FormatReportPathWithExtension(directory, output, capacity, timestamp, L".dmp");
}

[[nodiscard]] bool FormatStagedMarkerPath(const wchar_t* directory, wchar_t* output, size_t capacity, unsigned long long timestamp) noexcept
{
    BoundedWideWriter writer;
    writer.Begin(output, capacity);
    return directory != nullptr && AppendDirectorySeparator(writer, directory) && writer.Append(kStagedMarkerPrefix) &&
           writer.AppendUInt64(GetCurrentProcessId()) && writer.AppendChar(L'-') && writer.AppendUInt64(timestamp, kDumpTimeDigits) &&
           writer.Append(kStagedMarkerSuffix);
}

[[nodiscard]] bool ParseOwnedReportStem(std::wstring_view stem, std::wstring_view& normalizedStemOut) noexcept
{
    if (! stem.starts_with(kOwnedDumpPrefix))
        return false;

    std::wstring_view body = stem;
    body.remove_prefix(kOwnedDumpPrefix.size());
    constexpr size_t pidOffset = kDumpTimeDigits + 2;
    if (body.size() <= pidOffset || body.size() > pidOffset + 10 || body.substr(kDumpTimeDigits, 2) != L"-p")
        return false;

    const auto isDigit = [](wchar_t ch) noexcept { return ch >= L'0' && ch <= L'9'; };
    if (! std::ranges::all_of(body.substr(0, kDumpTimeDigits), isDigit) || ! std::ranges::all_of(body.substr(pidOffset), isDigit))
    {
        return false;
    }
    normalizedStemOut = stem;
    return true;
}

[[nodiscard]] bool TryGetOwnedDumpStem(std::wstring_view name, std::wstring_view& stemOut) noexcept
{
    constexpr std::wstring_view extension = L".dmp";
    if (! name.ends_with(extension))
        return false;
    name.remove_suffix(extension.size());
    return ParseOwnedReportStem(name, stemOut);
}

[[nodiscard]] bool TryGetOwnedSidecarStem(std::wstring_view name, std::wstring_view& stemOut) noexcept
{
    constexpr std::wstring_view extension = L".txt";
    if (! name.ends_with(extension) || name.ends_with(kOwnedFailureSuffix))
        return false;
    name.remove_suffix(extension.size());
    return ParseOwnedReportStem(name, stemOut);
}

[[nodiscard]] bool IsOwnedFailureReceiptName(std::wstring_view name) noexcept
{
    if (! name.ends_with(kOwnedFailureSuffix))
        return false;
    name.remove_suffix(kOwnedFailureSuffix.size());
    std::wstring_view unusedStem;
    return ParseOwnedReportStem(name, unusedStem);
}

[[nodiscard]] bool TryParseOwnedStagedMarkerPid(std::wstring_view name, DWORD& pidOut) noexcept
{
    pidOut = 0;
    if (! name.starts_with(kStagedMarkerPrefix) || ! name.ends_with(kStagedMarkerSuffix))
        return false;
    name.remove_prefix(kStagedMarkerPrefix.size());
    name.remove_suffix(kStagedMarkerSuffix.size());
    const size_t dash = name.find(L'-');
    if (dash == std::wstring_view::npos || dash == 0u || dash > 10u)
        return false;
    const std::wstring_view pidPart   = name.substr(0u, dash);
    const std::wstring_view stampPart = name.substr(dash + 1u);
    if (stampPart.size() != kDumpTimeDigits)
        return false;
    const auto isDigit = [](wchar_t ch) noexcept { return ch >= L'0' && ch <= L'9'; };
    if (! std::ranges::all_of(pidPart, isDigit) || ! std::ranges::all_of(stampPart, isDigit))
        return false;
    unsigned long long parsed = 0;
    for (const wchar_t ch : pidPart)
    {
        parsed = parsed * 10u + static_cast<unsigned long long>(ch - L'0');
        if (parsed > (std::numeric_limits<DWORD>::max)())
            return false;
    }
    pidOut = static_cast<DWORD>(parsed);
    return true;
}

[[nodiscard]] bool DeletePlainReportFile(const std::filesystem::path& path) noexcept
{
    const std::wstring extendedPath = Common::Paths::ToExtendedWin32Path(path.native());
    wil::unique_hfile file(
        CreateFileW(extendedPath.c_str(), FILE_READ_ATTRIBUTES | DELETE, FILE_SHARE_READ, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
    BY_HANDLE_FILE_INFORMATION info{};
    if (! file || ! GetFileInformationByHandle(file.get(), &info) || (info.dwFileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0)
        return false;

    FILE_DISPOSITION_INFO disposition{.DeleteFile = TRUE};
    return SetFileInformationByHandle(file.get(), FileDispositionInfo, &disposition, sizeof(disposition)) != FALSE;
}

[[nodiscard]] size_t PruneOldReports(const std::filesystem::path& directory, std::wstring_view pendingDump = {})
{
    const auto anchors = PinLocalDirectory(directory, false);
    if (anchors.empty())
        return 0;
    const std::filesystem::path localDir(StripExtendedDrivePrefix(directory.native()));
    const std::wstring pattern = Common::Paths::ToExtendedWin32Path((localDir / L"*").native());
    WIN32_FIND_DATAW found{};
    wil::unique_hfind search(FindFirstFileW(pattern.c_str(), &found));
    if (! search)
        return 0;

    std::vector<std::wstring> dumps;
    std::vector<std::wstring> sidecars;
    std::vector<std::wstring> failureReceipts;
    std::vector<std::wstring> stagedOrphans;
    const DWORD currentPid  = GetCurrentProcessId();
    const bool writerActive = InterlockedCompareExchange(&g_dumpThread, 0, 0) != 0;

    do
    {
        if ((found.dwFileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0)
            continue;
        const std::wstring_view fileName(found.cFileName);
        std::wstring_view stem;
        DWORD stagedPid = 0;
        if (TryGetOwnedDumpStem(fileName, stem))
        {
            dumps.emplace_back(fileName);
        }
        else if (TryGetOwnedSidecarStem(fileName, stem))
        {
            sidecars.emplace_back(fileName);
        }
        else if (IsOwnedFailureReceiptName(fileName))
        {
            failureReceipts.emplace_back(fileName);
        }
        else if (TryParseOwnedStagedMarkerPid(fileName, stagedPid) && (! writerActive || stagedPid != currentPid))
        {
            stagedOrphans.emplace_back(fileName);
        }
    } while (FindNextFileW(search.get(), &found));
    if (GetLastError() != ERROR_NO_MORE_FILES)
        return 0;
    search.reset();

    std::ranges::sort(dumps, [](const std::wstring& lhs, const std::wstring& rhs) noexcept { return lhs > rhs; });
    std::ranges::sort(failureReceipts, [](const std::wstring& lhs, const std::wstring& rhs) noexcept { return lhs > rhs; });

    const std::wstring_view strippedPending = StripExtendedDrivePrefix(pendingDump);
    std::vector<std::wstring> retainedStems;
    retainedStems.reserve((std::min)(dumps.size(), kKeepNewestReports) + 1u);

    size_t deleted = 0;
    for (size_t index = 0; index < dumps.size(); ++index)
    {
        auto path                         = localDir / dumps[index];
        const bool keepNewest             = index < kKeepNewestReports;
        const bool keepPending            = ! strippedPending.empty() && Common::Paths::NormalizedWindowsPathEqualsNoCase(path.native(), strippedPending);
        std::wstring_view currentStemView = dumps[index];
        currentStemView.remove_suffix(4u); // ".dmp"
        if (keepNewest || keepPending)
        {
            retainedStems.emplace_back(currentStemView);
            continue;
        }
        if (DeletePlainReportFile(path))
        {
            ++deleted;
            path.replace_extension(L".txt");
            static_cast<void>(DeletePlainReportFile(path));
        }
        else
        {
            retainedStems.emplace_back(currentStemView);
        }
    }

    for (const std::wstring& sidecar : sidecars)
    {
        std::wstring_view stem(sidecar);
        stem.remove_suffix(4u); // ".txt"
        const bool hasOwner  = std::ranges::any_of(retainedStems, [&](const std::wstring& kept) noexcept { return kept == stem; });
        const auto path      = localDir / sidecar;
        const bool isPending = ! strippedPending.empty() && Common::Paths::NormalizedWindowsPathEqualsNoCase(path.native(), strippedPending);
        if (! hasOwner && ! isPending && DeletePlainReportFile(path))
        {
            ++deleted;
        }
    }

    for (size_t index = kKeepNewestReports; index < failureReceipts.size(); ++index)
    {
        if (DeletePlainReportFile(localDir / failureReceipts[index]))
        {
            ++deleted;
        }
    }

    for (const std::wstring& staged : stagedOrphans)
    {
        if (DeletePlainReportFile(localDir / staged))
        {
            ++deleted;
        }
    }
    return deleted;
}

[[nodiscard]] bool DeleteOwnedFile(HANDLE file) noexcept
{
    FILE_DISPOSITION_INFO disposition{.DeleteFile = TRUE};
    return SetFileInformationByHandle(file, FileDispositionInfo, &disposition, sizeof(disposition)) != FALSE;
}

[[nodiscard]] bool WriteMarkerContents(HANDLE file, std::wstring_view dump) noexcept
{
    if (dump.size() >= kPathCapacity)
        return false;
    const wchar_t bom = 0xFEFF;
    const DWORD bytes = static_cast<DWORD>(dump.size() * sizeof(wchar_t));
    DWORD written     = 0;
    return WriteFile(file, &bom, sizeof(bom), &written, nullptr) && written == sizeof(bom) && WriteFile(file, dump.data(), bytes, &written, nullptr) &&
           written == bytes && FlushFileBuffers(file);
}

[[nodiscard]] bool ReplacePendingMarker(HANDLE file) noexcept
{
    const size_t nameBytes = wcslen(g_markerPath) * sizeof(wchar_t);
    auto* const rename     = reinterpret_cast<FILE_RENAME_INFO*>(g_markerRename);
    rename->Flags          = FILE_RENAME_FLAG_REPLACE_IF_EXISTS | FILE_RENAME_FLAG_POSIX_SEMANTICS;
    rename->RootDirectory  = nullptr;
    rename->FileNameLength = static_cast<DWORD>(nameBytes);
    std::memcpy(rename->FileName, g_markerPath, nameBytes + sizeof(wchar_t));
    const DWORD bytes = static_cast<DWORD>(offsetof(FILE_RENAME_INFO, FileName) + nameBytes + sizeof(wchar_t));
    if (SetFileInformationByHandle(file, FileRenameInfoEx, rename, bytes))
        return true;
    const DWORD error = GetLastError();
    if (error != ERROR_INVALID_PARAMETER && error != ERROR_INVALID_FUNCTION && error != ERROR_NOT_SUPPORTED && error != ERROR_CALL_NOT_IMPLEMENTED)
        return false;
    rename->Flags           = 0;
    rename->ReplaceIfExists = TRUE;
    return SetFileInformationByHandle(file, FileRenameInfo, rename, bytes) != FALSE;
}

void WriteFailureReceipt(
    EXCEPTION_POINTERS* exception, DWORD faultCode, unsigned long long timestamp, bool dumpWritten, std::string_view stage, DWORD win32Error) noexcept
{
    if (! FormatReportPathWithExtension(g_directory, g_failureReceiptPath, std::size(g_failureReceiptPath), timestamp, kOwnedFailureSuffix))
        return;

    const unsigned long long exceptionAddress =
        exception && exception->ExceptionRecord ? reinterpret_cast<unsigned long long>(exception->ExceptionRecord->ExceptionAddress) : 0ull;

    BoundedAsciiWriter body;
    body.Begin(g_failureReceiptBody, std::size(g_failureReceiptBody));
    const bool formatted = body.Append("pid=") && body.AppendUInt64(GetCurrentProcessId()) && body.Append("\r\ntid=") &&
                           body.AppendUInt64(GetCurrentThreadId()) && body.Append("\r\nexceptionCode=") && body.AppendHex(faultCode, 8u) &&
                           body.Append("\r\nexceptionAddress=") && body.AppendHex(exceptionAddress, sizeof(void*) * 2u) && body.Append("\r\ndumpWritten=") &&
                           body.AppendUInt64(dumpWritten ? 1u : 0u) && body.Append("\r\nstage=") && body.Append(stage) && body.Append("\r\nwin32Error=") &&
                           body.AppendUInt64(win32Error) && body.Append("\r\n");
    if (! formatted || body.length == 0u)
        return;

    const HANDLE receipt = CreateFileW(g_failureReceiptPath, GENERIC_WRITE | DELETE, 0, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (receipt == INVALID_HANDLE_VALUE)
        return;

    DWORD written     = 0;
    const DWORD bytes = static_cast<DWORD>(body.length);
    if (! WriteFile(receipt, g_failureReceiptBody, bytes, &written, nullptr) || written != bytes || ! FlushFileBuffers(receipt))
    {
        static_cast<void>(DeleteOwnedFile(receipt));
    }
    static_cast<void>(CloseHandle(receipt));
}

// Caller owns the single fault-writer slot. DbgHelp is linked without delay loading.
void WriteDumpAndMarker(EXCEPTION_POINTERS* exception, DWORD faultCode, unsigned long long timestamp, DWORD threadId = GetCurrentThreadId()) noexcept
{
    if (! FormatDumpPath(g_directory, g_dumpPath, std::size(g_dumpPath), timestamp))
    {
        WriteFailureReceipt(exception, faultCode, timestamp, false, "format", ERROR_FILENAME_EXCED_RANGE);
        return;
    }

    const HANDLE dump = CreateFileW(g_dumpPath, GENERIC_WRITE | DELETE, 0, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (dump == INVALID_HANDLE_VALUE)
    {
        WriteFailureReceipt(exception, faultCode, timestamp, false, "create", GetLastError());
        return;
    }

    MINIDUMP_EXCEPTION_INFORMATION information{};
    information.ThreadId          = threadId != 0u ? threadId : GetCurrentThreadId();
    information.ExceptionPointers = exception;
    information.ClientPointers    = FALSE;
    constexpr auto dumpType       = static_cast<MINIDUMP_TYPE>(MiniDumpWithIndirectlyReferencedMemory | MiniDumpScanMemory | MiniDumpWithThreadInfo |
                                                               MiniDumpWithUnloadedModules | MiniDumpWithHandleData);
    bool completed                = false;
    std::string_view failureStage = "minidump";
    DWORD failureError            = ERROR_WRITE_FAULT;
#ifdef ENABLE_TESTS
    if (g_forceDumpWriteFailureForTest.load(std::memory_order_acquire))
    {
        failureError = ERROR_DISK_FULL;
    }
    else
#endif
    {
        completed =
            MiniDumpWriteDump(GetCurrentProcess(), GetCurrentProcessId(), dump, dumpType, exception ? &information : nullptr, nullptr, nullptr) != FALSE;
        if (! completed)
        {
            const DWORD lastError = GetLastError();
            failureError          = lastError != ERROR_SUCCESS ? lastError : ERROR_WRITE_FAULT;
        }
        else if (! FlushFileBuffers(dump))
        {
            completed             = false;
            failureStage          = "flush";
            const DWORD lastError = GetLastError();
            failureError          = lastError != ERROR_SUCCESS ? lastError : ERROR_WRITE_FAULT;
        }
    }

    if (! completed)
    {
        static_cast<void>(DeleteOwnedFile(dump));
        static_cast<void>(CloseHandle(dump));
        WriteFailureReceipt(exception, faultCode, timestamp, false, failureStage, failureError);
        return;
    }
    static_cast<void>(CloseHandle(dump));

    if (! FormatStagedMarkerPath(g_directory, g_stagedMarkerPath, std::size(g_stagedMarkerPath), timestamp))
    {
        WriteFailureReceipt(exception, faultCode, timestamp, true, "marker-format", ERROR_FILENAME_EXCED_RANGE);
        return;
    }

    const HANDLE marker = CreateFileW(g_stagedMarkerPath, GENERIC_WRITE | DELETE, 0, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (marker == INVALID_HANDLE_VALUE)
    {
        WriteFailureReceipt(exception, faultCode, timestamp, true, "marker-create", GetLastError());
        return;
    }
    if (! WriteMarkerContents(marker, g_dumpPath) || ! ReplacePendingMarker(marker))
    {
        const DWORD markerError = GetLastError();
        static_cast<void>(DeleteOwnedFile(marker));
        WriteFailureReceipt(exception, faultCode, timestamp, true, "marker-publish", markerError != ERROR_SUCCESS ? markerError : ERROR_WRITE_FAULT);
    }
    static_cast<void>(CloseHandle(marker));
}

[[noreturn]] void ExitAfterCrash(DWORD code) noexcept
{
    static_cast<void>(TerminateProcess(GetCurrentProcess(), code));
    __fastfail(FAST_FAIL_FATAL_APP_EXIT);
}

[[noreturn]] void ReportFatal(EXCEPTION_POINTERS* exception, DWORD code) noexcept
{
    const auto thread = static_cast<LONG>(GetCurrentThreadId());
    const LONG writer = InterlockedCompareExchange(&g_dumpThread, thread, 0);
    if (writer == thread)
        ExitAfterCrash(code);
    if (writer != 0)
    {
        if (g_probePeer)
            static_cast<void>(SetEvent(g_probePeer.get()));
        static_cast<void>(WaitForSingleObject(g_dumpFinished.get(), INFINITE));
        ExitAfterCrash(g_exitCode.load(std::memory_order_acquire));
    }
    g_exitCode.store(code, std::memory_order_release);
    if (g_probePeer && WaitForSingleObject(g_probePeer.get(), 5000) != WAIT_OBJECT_0)
        ExitAfterCrash(ERROR_TIMEOUT);
    WriteDumpAndMarker(exception, code, CrashTimestamp());
    static_cast<void>(SetEvent(g_dumpFinished.get()));
    ExitAfterCrash(code);
}

[[noreturn]] void ReportCrtFailure(DWORD code) noexcept
{
    CONTEXT captured{};
    RtlCaptureContext(&captured);
    EXCEPTION_RECORD record{};
    record.ExceptionCode    = code;
    record.ExceptionFlags   = EXCEPTION_NONCONTINUABLE;
    record.ExceptionAddress = _ReturnAddress();
    EXCEPTION_POINTERS exception{&record, &captured};
    ReportFatal(&exception, code);
}

LONG WINAPI UnhandledFilter(EXCEPTION_POINTERS* exception) noexcept
{
    return WriteDumpForException(exception);
}

void OnTerminate() noexcept
{
    ReportCrtFailure(kTerminateCode);
}

void __cdecl OnPureCall() noexcept
{
    ReportCrtFailure(kPureCallCode);
}

void __cdecl OnInvalidParameter(const wchar_t*, const wchar_t*, const wchar_t*, unsigned int, uintptr_t) noexcept
{
    ReportCrtFailure(kInvalidParameterCode);
}

void __cdecl OnAbort(int) noexcept
{
    ReportCrtFailure(kAbortCode);
}

[[nodiscard]] HRESULT InstallHandlers(const std::filesystem::path& directory, bool createProductDirectories) noexcept
{
    try
    {
        if (g_installed.load(std::memory_order_acquire))
            return HRESULT_FROM_WIN32(ERROR_ALREADY_INITIALIZED);
        auto anchors = PinLocalDirectory(directory, createProductDirectories);
        if (anchors.empty())
            return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);

        const std::wstring_view rawDir = StripExtendedDrivePrefix(directory.native());
        const bool useExtended         = rawDir.size() >= MAX_PATH - kCrashNameCapacity;
        const std::wstring dirText     = useExtended ? Common::Paths::ToExtendedWin32Path(rawDir) : std::wstring(rawDir);
        if (dirText.size() >= kPathCapacity - kCrashNameCapacity)
            return HRESULT_FROM_WIN32(ERROR_FILENAME_EXCED_RANGE);

        BoundedWideWriter dirWriter;
        dirWriter.Begin(g_directory, std::size(g_directory));
        BoundedWideWriter markerWriter;
        markerWriter.Begin(g_markerPath, std::size(g_markerPath));
        if (! dirWriter.Append(dirText) || ! AppendDirectorySeparator(markerWriter, g_directory) || ! markerWriter.Append(kMarkerFileName))
            return E_INVALIDARG;

        ReserveCrashStack();
        g_dumpFinished.reset(CreateEventW(nullptr, TRUE, FALSE, nullptr));
        if (! g_dumpFinished)
            return HRESULT_FROM_WIN32(GetLastError());
        if (std::signal(SIGABRT, OnAbort) == SIG_ERR)
            return E_FAIL;
        static_cast<void>(_set_abort_behavior(0, _WRITE_ABORT_MSG | _CALL_REPORTFAULT));
        g_crashDirectoryAnchors = std::move(anchors);
        g_installed.store(true, std::memory_order_release);
        static_cast<void>(SetUnhandledExceptionFilter(UnhandledFilter));
        static_cast<void>(std::set_terminate(OnTerminate));
        static_cast<void>(_set_purecall_handler(OnPureCall));
        static_cast<void>(_set_invalid_parameter_handler(OnInvalidParameter));
        return S_OK;
    }
    catch (const std::bad_alloc&)
    {
        return E_OUTOFMEMORY;
    }
    catch (const std::exception&)
    {
        return E_FAIL;
    }
}

[[nodiscard]] std::wstring ReadMarkerDumpPath(HANDLE marker)
{
    LARGE_INTEGER length{};
    if (! GetFileSizeEx(marker, &length) || length.QuadPart < static_cast<LONGLONG>(sizeof(wchar_t)) ||
        length.QuadPart > static_cast<LONGLONG>(kPathCapacity * sizeof(wchar_t)) || (length.QuadPart % sizeof(wchar_t)) != 0)
        return {};
    const auto bytes = static_cast<DWORD>(length.QuadPart);
    std::wstring content(bytes / sizeof(wchar_t), L'\0');
    DWORD read = 0;
    if (! ReadFile(marker, content.data(), bytes, &read, nullptr) || read != bytes)
        return {};
    if (! content.empty() && content.front() == 0xFEFF)
        content.erase(0, 1);
    while (! content.empty() &&
           (content.back() == L'\0' || content.back() == L'\r' || content.back() == L'\n' || content.back() == L' ' || content.back() == L'\t'))
        content.pop_back();
    return content;
}

[[nodiscard]] bool IsLocalDump(const std::filesystem::path& directory, std::wstring_view dump)
{
    if (dump.empty() || dump.find(L'\0') != std::wstring_view::npos)
        return false;
    const std::filesystem::path dirPath(StripExtendedDrivePrefix(directory.native()));
    const std::filesystem::path dumpPath(StripExtendedDrivePrefix(dump));
    if (! Common::Paths::NormalizedWindowsPathEqualsNoCase(dumpPath.parent_path().native(), dirPath.native()) ||
        ! Common::Paths::NormalizedWindowsPathEqualsNoCase(dumpPath.extension().native(), L".dmp"))
    {
        return false;
    }
    const std::wstring extendedDump = Common::Paths::ToExtendedWin32Path(dumpPath.native());
    const DWORD attributes          = GetFileAttributesW(extendedDump.c_str());
    return attributes != INVALID_FILE_ATTRIBUTES && (attributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) == 0;
}

[[nodiscard]] std::optional<PendingReport> PeekPendingFrom(const std::filesystem::path& directory)
{
    const auto anchors = PinLocalDirectory(directory, false);
    if (anchors.empty())
        return std::nullopt;

    const std::filesystem::path localDir(StripExtendedDrivePrefix(directory.native()));
    const std::wstring extendedMarkerPath = Common::Paths::ToExtendedWin32Path((localDir / kMarkerFileName).native());
    wil::unique_hfile marker(CreateFileW(extendedMarkerPath.c_str(),
                                         GENERIC_READ,
                                         FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                         nullptr,
                                         OPEN_EXISTING,
                                         FILE_FLAG_OPEN_REPARSE_POINT,
                                         nullptr));
    if (! marker)
    {
        if (GetLastError() == ERROR_FILE_NOT_FOUND)
            static_cast<void>(PruneOldReports(directory));
        return std::nullopt;
    }
    BY_HANDLE_FILE_INFORMATION info{};
    if (! GetFileInformationByHandle(marker.get(), &info) || (info.dwFileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0)
        return std::nullopt;

    std::wstring rawDumpPath = ReadMarkerDumpPath(marker.get());
    PendingReport report{};
    report.directory           = directory;
    report.rawMarkerDumpPath   = rawDumpPath;
    report.dumpPath            = IsLocalDump(directory, rawDumpPath) ? std::move(rawDumpPath) : std::wstring{};
    report.markerVolumeSerial  = info.dwVolumeSerialNumber;
    report.markerFileIndexHigh = info.nFileIndexHigh;
    report.markerFileIndexLow  = info.nFileIndexLow;
    report.markerLastWriteTime = info.ftLastWriteTime;
    report.markerFileSizeHigh  = info.nFileSizeHigh;
    report.markerFileSizeLow   = info.nFileSizeLow;
    return report;
}

[[nodiscard]] bool AcknowledgePendingReportImpl(const PendingReport& report)
{
    const auto anchors = PinLocalDirectory(report.directory, false);
    if (anchors.empty())
        return false;

    const std::filesystem::path localDir(StripExtendedDrivePrefix(report.directory.native()));
    const std::wstring extendedMarkerPath = Common::Paths::ToExtendedWin32Path((localDir / kMarkerFileName).native());
    wil::unique_hfile marker(CreateFileW(extendedMarkerPath.c_str(), GENERIC_READ | DELETE, 0, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
    if (! marker)
        return false;

    BY_HANDLE_FILE_INFORMATION info{};
    if (! GetFileInformationByHandle(marker.get(), &info) || (info.dwFileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0)
        return false;

    const bool identityMatches = info.dwVolumeSerialNumber == report.markerVolumeSerial && info.nFileIndexHigh == report.markerFileIndexHigh &&
                                 info.nFileIndexLow == report.markerFileIndexLow &&
                                 info.ftLastWriteTime.dwLowDateTime == report.markerLastWriteTime.dwLowDateTime &&
                                 info.ftLastWriteTime.dwHighDateTime == report.markerLastWriteTime.dwHighDateTime &&
                                 info.nFileSizeHigh == report.markerFileSizeHigh && info.nFileSizeLow == report.markerFileSizeLow;
    if (! identityMatches)
        return false;

    if (ReadMarkerDumpPath(marker.get()) != report.rawMarkerDumpPath)
        return false;

    if (! DeleteOwnedFile(marker.get()))
        return false;
    marker.reset();

    try
    {
        static_cast<void>(PruneOldReports(report.directory, report.dumpPath));
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        // The report has already been acknowledged. Retention can retry on the next normal startup.
    }
    return true;
}

[[nodiscard]] std::optional<PendingReport> TakePendingFrom(const std::filesystem::path& directory)
{
    const auto report = PeekPendingFrom(directory);
    if (! report || ! AcknowledgePendingReport(*report))
        return std::nullopt;
    return report;
}

#if defined(RS_ASAN_DEBUG_BUILD) || defined(__SANITIZE_ADDRESS__)
constexpr DWORD kProbeCode = 0xE000CAFEu;
#else
constexpr DWORD kProbeCode = EXCEPTION_ACCESS_VIOLATION;
#endif

[[noreturn]] void RaiseProbe() noexcept
{
    RaiseException(kProbeCode, EXCEPTION_NONCONTINUABLE, 0, nullptr);
    ExitAfterCrash(kProbeCode);
}

DWORD WINAPI ProbeWorker(void* start) noexcept
{
    ReserveCrashStack();
    if (WaitForSingleObject(static_cast<HANDLE>(start), INFINITE) != WAIT_OBJECT_0)
        return 1;
    __try
    {
        RaiseProbe();
    }
    __except (WriteDumpForException(GetExceptionInformation()))
    {
        ExitAfterCrash(ERROR_UNHANDLED_EXCEPTION);
    }
}
} // namespace

HRESULT Install() noexcept
{
    try
    {
        return InstallHandlers(DefaultDirectory(), true);
    }
    catch (const std::bad_alloc&)
    {
        return E_OUTOFMEMORY;
    }
    catch (const std::exception&)
    {
        return E_FAIL;
    }
}

HRESULT InstallForProbe(const std::filesystem::path& directory) noexcept
{
    return InstallHandlers(directory, false);
}

void ReleaseCleanSelfTestDirectory() noexcept
{
    if (! g_installed.load(std::memory_order_acquire) || InterlockedCompareExchange(&g_dumpThread, 0, 0) != 0)
        return;

    g_installed.store(false, std::memory_order_release);
    g_crashDirectoryAnchors.clear();
    if (g_directory[0] != L'\0')
    {
        static_cast<void>(RemoveDirectoryW(g_directory));
        g_directory[0]  = L'\0';
        g_markerPath[0] = L'\0';
    }
}

int WriteDumpForException(EXCEPTION_POINTERS* exception) noexcept
{
    if (g_installed.load(std::memory_order_acquire))
        ReportFatal(exception, exception && exception->ExceptionRecord ? exception->ExceptionRecord->ExceptionCode : kTerminateCode);
    return EXCEPTION_EXECUTE_HANDLER;
}

HRESULT WriteExceptionDump(const EXCEPTION_RECORD* exceptionRecord, const CONTEXT* contextRecord, DWORD threadId, DWORD fallbackExceptionCode) noexcept
{
    if (! g_installed.load(std::memory_order_acquire))
        return S_FALSE;

    const auto self = static_cast<LONG>(GetCurrentThreadId());
    const LONG prev = InterlockedCompareExchange(&g_dumpThread, self, 0);
    if (prev != 0)
        return HRESULT_FROM_WIN32(ERROR_BUSY);

    EXCEPTION_RECORD localRecord{};
    if (exceptionRecord)
        localRecord = *exceptionRecord;
    if (localRecord.ExceptionCode == 0u)
        localRecord.ExceptionCode = fallbackExceptionCode != 0u ? fallbackExceptionCode : kTerminateCode;

    CONTEXT localContext{};
    if (contextRecord)
        localContext = *contextRecord;
    else
        RtlCaptureContext(&localContext);

    EXCEPTION_POINTERS pointers{&localRecord, &localContext};
    g_exitCode.store(localRecord.ExceptionCode, std::memory_order_release);
    WriteDumpAndMarker(&pointers, localRecord.ExceptionCode, CrashTimestamp(), threadId);
    static_cast<void>(SetEvent(g_dumpFinished.get()));
    return S_OK;
}

std::optional<PendingReport> PeekPendingReport()
{
    return PeekPendingFrom(DefaultDirectory());
}

bool AcknowledgePendingReport(const PendingReport& report) noexcept
{
    try
    {
        return AcknowledgePendingReportImpl(report);
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        return false;
    }
}

std::optional<PendingReport> TakePendingReport()
{
    return TakePendingFrom(DefaultDirectory());
}

[[noreturn]] void TriggerCrashTest(bool overlapWorkers) noexcept
{
    if (! overlapWorkers)
        RaiseProbe();

    g_probePeer.reset(CreateEventW(nullptr, TRUE, FALSE, nullptr));
    wil::unique_handle start(CreateEventW(nullptr, TRUE, FALSE, nullptr));
    if (! g_probePeer || ! start)
        ExitAfterCrash(2);
    wil::unique_handle first(CreateThread(nullptr, 0, ProbeWorker, start.get(), 0, nullptr));
    wil::unique_handle second(CreateThread(nullptr, 0, ProbeWorker, start.get(), 0, nullptr));
    if (! first || ! second || ! SetEvent(start.get()))
        ExitAfterCrash(2);
    static_cast<void>(WaitForSingleObject(first.get(), INFINITE));
    ExitAfterCrash(2);
}

#ifdef ENABLE_TESTS
std::filesystem::path GetCrashMarkerPathForTest()
{
    const auto directory = DefaultDirectory();
    return directory.empty() ? std::filesystem::path{} : directory / kMarkerFileName;
}

std::filesystem::path BuildDumpPathForTest(const std::filesystem::path& dir)
{
    std::wstring path(kPathCapacity, L'\0');
    if (! FormatDumpPath(dir.c_str(), path.data(), path.size(), CrashTimestamp()))
        return {};
    path.resize(std::wcslen(path.c_str()));
    return std::filesystem::path(std::move(path));
}

size_t PruneOldReportsForTest(const std::filesystem::path& dir, std::wstring_view pendingDump)
{
    return PruneOldReports(dir, pendingDump);
}

HRESULT WriteMarkerFileForTest(const std::filesystem::path& markerPath, std::wstring_view dumpPath) noexcept
{
    if (markerPath.empty())
        return E_INVALIDARG;
    try
    {
        const std::wstring extendedPath = Common::Paths::ToExtendedWin32Path(markerPath.native());
        wil::unique_hfile file(CreateFileW(extendedPath.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr));
        if (! file)
            return HRESULT_FROM_WIN32(GetLastError());
        return WriteMarkerContents(file.get(), dumpPath) ? S_OK : E_FAIL;
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        return E_FAIL;
    }
}

std::wstring ReadMarkerDumpPathForTest(const std::filesystem::path& markerPath)
{
    const std::wstring extendedPath = Common::Paths::ToExtendedWin32Path(markerPath.native());
    wil::unique_hfile marker(CreateFileW(extendedPath.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
    return marker ? ReadMarkerDumpPath(marker.get()) : std::wstring{};
}

std::optional<PendingReport> PeekPendingReportForTest(const std::filesystem::path& directory, bool interactive)
{
    return interactive ? PeekPendingFrom(directory) : std::nullopt;
}

bool AcknowledgePendingReportForTest(const PendingReport& report) noexcept
{
    return AcknowledgePendingReport(report);
}

std::optional<PendingReport> TakePendingReportForTest(const std::filesystem::path& directory, bool interactive)
{
    return interactive ? TakePendingFrom(directory) : std::nullopt;
}

void FailNextDumpWriteForProbeTest(bool fail) noexcept
{
    g_forceDumpWriteFailureForTest.store(fail, std::memory_order_release);
}
#endif
} // namespace CrashHandler
