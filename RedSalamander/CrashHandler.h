#pragma once

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#include <cstddef>
#include <filesystem>
#include <optional>
#include <string>
#include <string_view>

namespace CrashHandler
{
struct PendingReport
{
    std::filesystem::path directory;
    std::wstring dumpPath;
    DWORD markerVolumeSerial  = 0;
    DWORD markerFileIndexHigh = 0;
    DWORD markerFileIndexLow  = 0;
    FILETIME markerLastWriteTime{};
    DWORD markerFileSizeHigh = 0;
    DWORD markerFileSizeLow  = 0;
    std::wstring rawMarkerDumpPath;
};

// Initialize local crash state and all fatal entry points before ordinary startup.
[[nodiscard]] HRESULT Install() noexcept;
// The caller acquires the directory through the governed test sandbox first.
[[nodiscard]] HRESULT InstallForProbe(const std::filesystem::path& directory) noexcept;
void ReleaseCleanSelfTestDirectory() noexcept;

// Production fatal paths write once and exit. Harness-only SEH filters can continue to their own diagnostics.
[[nodiscard]] int WriteDumpForException(EXCEPTION_POINTERS* exceptionPointers) noexcept;

// Synchronous minidump writer used by external fault hosts (such as DxUi::Failure::ProcessHooks)
// whose own dispatcher owns process termination after the dump completes.
[[nodiscard]] HRESULT WriteExceptionDump(const EXCEPTION_RECORD* exceptionRecord,
                                         const CONTEXT* contextRecord,
                                         DWORD threadId,
                                         DWORD fallbackExceptionCode) noexcept;

// Interactive startup reads and verifies the pending notice before persisting any quarantine choice,
// then acknowledges the exact notice that was read.
[[nodiscard]] std::optional<PendingReport> PeekPendingReport();
[[nodiscard]] bool AcknowledgePendingReport(const PendingReport& report) noexcept;

// Interactive startup helper for tests/callers that consume the marker immediately.
[[nodiscard]] std::optional<PendingReport> TakePendingReport();

[[noreturn]] void TriggerCrashTest(bool overlapWorkers) noexcept;

#ifdef ENABLE_TESTS
// Test-only entry points for dump naming, retention and marker I/O in the owned test folder.
[[nodiscard]] std::filesystem::path GetCrashMarkerPathForTest();
[[nodiscard]] std::filesystem::path BuildDumpPathForTest(const std::filesystem::path& dir);
[[nodiscard]] size_t PruneOldReportsForTest(const std::filesystem::path& dir, std::wstring_view pendingDump = {});
[[nodiscard]] HRESULT WriteMarkerFileForTest(const std::filesystem::path& markerPath, std::wstring_view dumpPath) noexcept;
[[nodiscard]] std::wstring ReadMarkerDumpPathForTest(const std::filesystem::path& markerPath);
[[nodiscard]] std::optional<PendingReport> PeekPendingReportForTest(const std::filesystem::path& directory, bool interactive);
[[nodiscard]] bool AcknowledgePendingReportForTest(const PendingReport& report) noexcept;
[[nodiscard]] std::optional<PendingReport> TakePendingReportForTest(const std::filesystem::path& directory, bool interactive);
void FailNextDumpWriteForProbeTest(bool fail) noexcept;
#endif
} // namespace CrashHandler
