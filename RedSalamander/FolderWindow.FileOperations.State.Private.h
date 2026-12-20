#pragma once

#include "FolderWindow.FileOperationsInternal.h"

#include <utility>

namespace FolderWindowFileOperationsStateInternal
{
#ifdef ENABLE_TESTS
// Test-only checkpoint after a positive bridge write. The default requires a
// partial identity-owned stage; the popup fixture may opt into any positive
// write. Task IDs name current waiters, not earlier arrivals.
struct SelfTestProgressIoGate final
{
    SelfTestProgressIoGate() noexcept                                = default;
    SelfTestProgressIoGate(const SelfTestProgressIoGate&)            = delete;
    SelfTestProgressIoGate(SelfTestProgressIoGate&&)                 = delete;
    SelfTestProgressIoGate& operator=(const SelfTestProgressIoGate&) = delete;
    SelfTestProgressIoGate& operator=(SelfTestProgressIoGate&&)      = delete;

    bool Arm(bool anyPositiveBridgeWrite = false) noexcept
    {
        std::scoped_lock lock(mutex);
        if (! waiters.empty())
            return false;
        timedOut = false;
        allowAnyPositiveWrite.store(anyPositiveBridgeWrite, std::memory_order_release);
        armed.store(true, std::memory_order_release);
        return true;
    }
    void Release() noexcept
    {
        {
            std::scoped_lock lock(mutex);
            armed.store(false, std::memory_order_release);
        }
        cv.notify_all();
    }
    [[nodiscard]] bool HasEntered(uint64_t taskId) noexcept
    {
        std::scoped_lock lock(mutex);
        return std::ranges::find(waiters, taskId) != waiters.end();
    }
    [[nodiscard]] bool TimedOut() noexcept
    {
        std::scoped_lock lock(mutex);
        return timedOut;
    }
    [[nodiscard]] bool AllowsAnyPositiveWrite() const noexcept
    {
        return armed.load(std::memory_order_acquire) && allowAnyPositiveWrite.load(std::memory_order_acquire);
    }
    template <typename CancelPredicate> void Pause(uint64_t taskId, CancelPredicate&& cancelled) noexcept
    {
        if (! armed.load(std::memory_order_acquire))
            return;
        std::unique_lock lock(mutex);
        if (! armed.load(std::memory_order_relaxed) || cancelled())
            return;
        waiters.push_back(taskId);
        const auto deadline = std::chrono::steady_clock::now() + std::chrono::seconds(30);
        while (armed.load(std::memory_order_relaxed) && ! cancelled())
        {
            if (std::chrono::steady_clock::now() >= deadline)
            {
                timedOut = true;
                break;
            }
            cv.wait_for(lock, std::chrono::milliseconds(100));
        }
        const auto found = std::ranges::find(waiters, taskId);
        if (found != waiters.end())
            waiters.erase(found);
    }

    std::mutex mutex;
    std::condition_variable cv;
    std::vector<uint64_t> waiters;
    std::atomic<bool> armed{false};
    std::atomic<bool> allowAnyPositiveWrite{false};
    bool timedOut = false;
};

extern SelfTestProgressIoGate g_fileOpsProgressIoGateForSelfTest;

struct SelfTestPausePoint final
{
    SelfTestPausePoint()                                     = default;
    SelfTestPausePoint(const SelfTestPausePoint&)            = delete;
    SelfTestPausePoint& operator=(const SelfTestPausePoint&) = delete;
    SelfTestPausePoint(SelfTestPausePoint&&)                 = delete;
    SelfTestPausePoint& operator=(SelfTestPausePoint&&)      = delete;

    std::atomic<bool> enabled{false};
    std::atomic<bool> entered{false};
    std::atomic<bool> releaseRequested{false};
    std::atomic<unsigned int> activeWaiters{0u};
    std::atomic<bool> timedOut{false};
    std::mutex targetMutex;
    std::wstring targetSource;
    std::atomic<uint64_t> targetTask{0u};
    bool targetClaimed = false;

    void Set(bool isEnabled) noexcept
    {
        if (isEnabled)
        {
            entered.store(false, std::memory_order_release);
            releaseRequested.store(false, std::memory_order_release);
            timedOut.store(false, std::memory_order_release);
            enabled.store(true, std::memory_order_release);
            return;
        }

        enabled.store(false, std::memory_order_release);
        releaseRequested.store(true, std::memory_order_release);
    }

    [[nodiscard]] bool HasEntered() const noexcept
    {
        return entered.load(std::memory_order_acquire);
    }

    [[nodiscard]] bool HasTimedOut() const noexcept
    {
        return timedOut.load(std::memory_order_acquire);
    }

    // A synthetic source path claims exactly one task before it starts running;
    // callers must release and drain the previous waiter before arming again.
    [[nodiscard]] bool ArmForSource(std::wstring_view source) noexcept
    {
        std::scoped_lock lock(targetMutex);
        if (source.empty() || targetClaimed || activeWaiters.load(std::memory_order_acquire) != 0u || enabled.load(std::memory_order_acquire))
            return false;
        targetSource.assign(source);
        targetTask.store(0u, std::memory_order_release);
        Set(true);
        return true;
    }

    [[nodiscard]] bool HasEnteredForTask(uint64_t taskId) const noexcept
    {
        return taskId != 0u && targetTask.load(std::memory_order_acquire) == taskId && HasEntered();
    }

    void Release() noexcept
    {
        enabled.store(false, std::memory_order_release);
        releaseRequested.store(true, std::memory_order_release);
    }

    template <typename CancelPredicate> void PauseUntil(ULONGLONG bailoutMs, CancelPredicate&& cancelled) noexcept
    {
        if (! enabled.load(std::memory_order_acquire) || cancelled())
        {
            return;
        }

        activeWaiters.fetch_add(1u, std::memory_order_acq_rel);
        const auto releaseWaiter = wil::scope_exit([&]() noexcept { activeWaiters.fetch_sub(1u, std::memory_order_acq_rel); });
        entered.store(true, std::memory_order_release);
        const auto clearEntered   = wil::scope_exit([&]() noexcept { entered.store(false, std::memory_order_release); });
        const ULONGLONG startTick = GetTickCount64();
        while (! releaseRequested.load(std::memory_order_acquire) && enabled.load(std::memory_order_acquire) && ! cancelled())
        {
            const ULONGLONG nowTick = GetTickCount64();
            if (nowTick >= startTick && (nowTick - startTick) > bailoutMs)
            {
                timedOut.store(true, std::memory_order_release);
                break;
            }
            Sleep(1);
        }
    }

    void Pause(ULONGLONG bailoutMs) noexcept
    {
        PauseUntil(bailoutMs, []() noexcept { return false; });
    }

    template <typename CancelPredicate>
    bool PauseForSource(std::wstring_view source, uint64_t taskId, ULONGLONG bailoutMs, CancelPredicate&& cancelled) noexcept
    {
        {
            std::scoped_lock lock(targetMutex);
            if (! enabled.load(std::memory_order_acquire) || targetClaimed || targetSource != source || taskId == 0u ||
                (targetTask.load(std::memory_order_acquire) != 0u && targetTask.load(std::memory_order_relaxed) != taskId))
                return false;
            targetClaimed = true;
            targetTask.store(taskId, std::memory_order_release);
        }
        PauseUntil(bailoutMs, std::forward<CancelPredicate>(cancelled));
        {
            std::scoped_lock lock(targetMutex);
            targetClaimed = false;
        }
        return true;
    }
};

extern std::atomic<unsigned int> g_fileOpsBridgePipelineMode;
extern std::atomic<unsigned int> g_fileOpsBridgeProducerDelayMs;
extern std::atomic<uint64_t> g_fileOpsBridgeTraversalDepthLimitOverride;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextFileCopyCount;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextFileCopyAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextSourceGetSizeCount;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextSourceGetSizeAttempts;
extern std::atomic<HRESULT> g_fileOpsBridgeFailNextSourceGetSizeStatus;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextDestinationGetSizeCount;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextDestinationGetSizeAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextDestinationOpenCount;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextDestinationOpenAttempts;
extern std::atomic<HRESULT> g_fileOpsBridgeFailNextDestinationOpenStatus;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextDestinationBasicInfoCount;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextDestinationBasicInfoAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeNullNextSourceReaderCount;
extern std::atomic<unsigned long> g_fileOpsBridgeNullNextSourceReaderAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeReportWrongDestinationSizeCount;
extern std::atomic<unsigned long> g_fileOpsBridgeReportWrongDestinationSizeAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextStageEntropyCount;
extern std::atomic<unsigned long> g_fileOpsBridgeFailNextStageEntropyAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeOverReportNextReadCount;
extern std::atomic<unsigned long> g_fileOpsBridgeOverReportNextReadAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgePrematureEofNextReadCount;
extern std::atomic<unsigned long> g_fileOpsBridgePrematureEofNextReadAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeUnderConsumeNextWriteCount;
extern std::atomic<unsigned long> g_fileOpsBridgeUnderConsumeNextWriteAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeOverReportNextWriteCount;
extern std::atomic<unsigned long> g_fileOpsBridgeOverReportNextWriteAttempts;
extern std::atomic<HRESULT> g_fileOpsBridgeNextWriteFailure;
extern std::atomic<bool> g_fileOpsBridgeInjectHostileChildNames;
extern std::atomic<unsigned long> g_fileOpsBridgeInjectHostileChildNameAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeInjectFileReparseCount;
extern std::atomic<unsigned long> g_fileOpsBridgeInjectFileReparseAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeInjectRootDirectoryReparseCount;
extern std::atomic<unsigned long> g_fileOpsBridgeInjectRootDirectoryReparseAttempts;
extern std::atomic<unsigned long> g_fileOpsBridgeInjectedRootBoundDirectoryCount;
extern std::atomic<int> g_fileOpsBridgeReparsePolicyOverride;
extern std::atomic<unsigned long> g_fileOpsBridgeReplacePublishedDestinationAttempts;
extern std::atomic<unsigned long> g_fileOpsManagedCleanupKnownNonCommitCount;
extern std::atomic<unsigned long> g_fileOpsManagedCleanupKnownNonCommitAttempts;
extern std::atomic<HRESULT> g_fileOpsManagedCleanupKnownNonCommitStatus;
extern std::atomic<unsigned long> g_fileOpsPermanentDeleteKnownNonCommitCount;
extern std::atomic<unsigned long> g_fileOpsPermanentDeleteKnownNonCommitAttempts;
extern std::atomic<HRESULT> g_fileOpsPermanentDeleteKnownNonCommitStatus;
extern std::atomic<unsigned long> g_fileOpsManagedCleanupUnknownOutcomeCount;
extern std::atomic<unsigned long> g_fileOpsManagedCleanupUnknownOutcomeAttempts;
extern std::atomic<uint64_t> g_fileOpsBulkDeleteProviderCalls;
extern std::atomic<unsigned long> g_fileOpsVerificationForceHostReadbackCount;
extern std::atomic<unsigned long> g_fileOpsVerificationForceHostReadbackAttempts;
extern std::atomic<unsigned long> g_fileOpsVerificationForceUnavailableCount;
extern std::atomic<unsigned long> g_fileOpsVerificationForceUnavailableAttempts;
extern std::atomic<unsigned long> g_fileOpsVerificationForceMismatchCount;
extern std::atomic<unsigned long> g_fileOpsVerificationForceMismatchAttempts;
extern std::atomic<bool> g_fileOpsAutoConcurrencyOverrideEnabled;
extern std::atomic<unsigned int> g_fileOpsAutoConcurrencyOverridePreferred;
extern std::atomic<uint32_t> g_fileOpsAutoConcurrencyOverrideStorageKind;
extern std::atomic<bool> g_fileOpsTransferTuningOverrideEnabled;
extern std::atomic<uint32_t> g_fileOpsTransferTuningOverride;
extern std::atomic<int> g_fileOpsCancelAtProgressPhase;
extern std::atomic<unsigned int> g_fileOpsCancelAtProgressPhaseRemaining;
extern std::atomic<unsigned int> g_fileOpsCancelAtProgressPhaseFired;
// I35 R10.5: the preferred concurrency every storage path under `prefix` reports in a self-test.
struct FileOpsStoragePathConcurrencyOverride final
{
    std::wstring prefix;
    unsigned int preferredConcurrency = 1u;
    uint32_t storageKind              = FILESYSTEM_STORAGE_UNKNOWN;
};
extern std::mutex g_fileOpsStoragePathConcurrencyOverrideMutex;
extern std::vector<FileOpsStoragePathConcurrencyOverride> g_fileOpsStoragePathConcurrencyOverrides;
extern SelfTestPausePoint g_fileOpsPostFinishedCompletionPausePoint;
extern SelfTestPausePoint g_fileOpsFallbackWorkerReturnPausePoint;
extern SelfTestPausePoint g_fileOpsBridgeMoveSourceCleanupPausePoint;
extern SelfTestPausePoint g_fileOpsLostRemovalReplyPausePoint;
extern std::atomic<ULONGLONG> g_fileOpsBridgeMoveSourceCleanupPauseBailoutMs;
extern std::atomic<bool> g_fileOpsSameFileProbeSharingUnenforcedForSelfTest;
extern SelfTestPausePoint g_fileOpsBridgeDirectoryRestorePausePoint;
extern std::mutex g_fileOpsBridgeDirectoryRestorePauseMutex;
extern std::wstring g_fileOpsBridgeDirectoryRestorePausePath;
extern SelfTestPausePoint g_fileOpsBridgePublishedDestinationRetryPausePoint;
extern SelfTestPausePoint g_fileOpsCollectedCopyLockedRetryPausePoint;
extern SelfTestPausePoint g_fileOpsConflictMetadataPausePoint;
extern SelfTestPausePoint g_fileOpsKeepBothNestedConflictPausePoint;
extern SelfTestPausePoint g_fileOpsKeepBothPublicationPausePoint;
extern SelfTestPausePoint g_fileOpsInlineRenameBeforeMutationPausePoint;
extern SelfTestPausePoint g_fileOpsBatchRenameBeforeExecutionPausePoint;
extern SelfTestPausePoint g_fileOpsBatchRenameBeforeMutationPausePoint;
extern std::atomic<FileOpsBatchRenameReceiptFaultForSelfTest> g_fileOpsBatchRenameReceiptFault;
extern std::atomic<FileOpsRecycleDeleteReceiptFaultForSelfTest> g_fileOpsRecycleDeleteReceiptFault;
extern SelfTestPausePoint g_fileOpsRecycleEscalationBeforeBindPausePoint;
extern SelfTestPausePoint g_fileOpsPermanentDeleteBeforeBindPausePoint;
extern SelfTestPausePoint g_fileOpsPermanentDeleteBeforeRecheckPausePoint;
extern SelfTestPausePoint g_fileOpsPermanentDeleteBeforeLiveOutputGuardPausePoint;
extern SelfTestPausePoint g_fileOpsLiveOutputPublishedPausePoint;
extern SelfTestPausePoint g_fileOpsVerificationReadbackPausePoint;
extern SelfTestPausePoint g_fileOpsSelectedLeafDiscoveryPublishedPausePoint;
extern SelfTestPausePoint g_fileOpsBridgeOpenListingPausePoint;
extern SelfTestPausePoint g_fileOpsPreparingBeforePublishPausePoint;
extern SelfTestPausePoint g_changeAttributesAfterFirstItemPausePoint;
extern std::atomic<bool> g_changeAttributesFailReadOnlyRestore;
extern SelfTestPausePoint g_fileOpsTransferInterlockPausePoint;
extern SelfTestPausePoint g_fileOpsPackBeforePublishPausePoint;
extern SelfTestPausePoint g_fileOpsUnpackBeforePublishPausePoint;
extern SelfTestPausePoint g_fileOpsConflictConvergenceItemPausePoint;
extern std::atomic<unsigned long> g_fileOpsNativeMoveCreateDirectoryRaceCount;
extern std::atomic<unsigned long> g_fileOpsNativeMoveCreateDirectoryRaceAttempts;
extern std::atomic<DWORD> g_fileOpsInlineRenameAdmissionThreadId;
extern std::atomic<DWORD> g_fileOpsInlineRenameExecutionThreadId;
extern std::atomic<unsigned long> g_fileOpsInlineRenameExecutionAttempts;
extern std::atomic<ULONGLONG> g_fileOpsConflictMetadataPauseBailoutMs;

[[nodiscard]] FileOpsBridgePipelineMode GetBridgePipelineModeOverride() noexcept;
[[nodiscard]] unsigned int GetBridgeProducerDelayMsForSelfTest() noexcept;
void MaybePauseAfterTaskFinishedBeforeSummaryForSelfTest() noexcept;
// C1: the strategy each task's first transfer plan holds once Preparing has qualified its shapes,
// kept per task id in a small ring so a case can assert a Preparing fact after the task is gone.
struct PreparedTransferRecordForSelfTest final
{
    uint64_t taskId       = 0u;
    uint8_t firstStrategy = 0u;
    uint32_t strategyMask = 0u; // one bit per FileOperations::OperationStrategy value
    uint32_t planCount    = 0u;
};
extern std::mutex g_fileOpsPreparedTransferStrategyMutex;
extern std::array<PreparedTransferRecordForSelfTest, 64> g_fileOpsPreparedTransferStrategies;
extern size_t g_fileOpsPreparedTransferStrategyNext;
void RecordPreparedTransferStrategyForSelfTest(const FolderWindow::FileOperationState::Task& task) noexcept;
[[nodiscard]] bool RunMutationInterlockLookupDifferentialForSelfTest(std::wstring& failure) noexcept;
#endif

[[nodiscard]] uint64_t PerfNowUs() noexcept;
[[nodiscard]] uint64_t PerfElapsedUs(uint64_t startUs) noexcept;

inline constexpr std::wstring_view kFileOpsAppId                    = L"RedSalamander";
inline constexpr std::wstring_view kFileOpsIssuesPaneWindowId       = L"FileOperationsIssuesPane";
inline constexpr std::wstring_view kFileOpsPopupWindowId            = L"FileOperationsPopup";
inline constexpr std::wstring_view kFileOpsPopupExpandedWindowId    = L"FileOperationsPopupExpanded";
inline constexpr std::wstring_view kDiagnosticsLogPrefix            = L"FileOperations-";
inline constexpr std::wstring_view kDiagnosticsLogExtension         = L".jsonl";
inline constexpr std::wstring_view kDiagnosticsIssueReportPrefix    = L"FileOperations-Issues-";
inline constexpr std::wstring_view kDiagnosticsIssueReportExtension = L".txt";
inline constexpr size_t kMaxCompletedTaskSummaries                  = 24u;
inline constexpr size_t kMaxTaskIssueDiagnostics                    = 128u;
inline constexpr size_t kDefaultMaxDiagnosticsInMemory              = 256u;
inline constexpr size_t kDefaultMaxDiagnosticsPerFlush              = 64u;
inline constexpr size_t kDefaultMaxDiagnosticsLogFiles              = 14u;
inline constexpr size_t kDefaultMaxDiagnosticsIssueReportFiles      = 60u;
inline constexpr ULONGLONG kDefaultDiagnosticsFlushIntervalMs       = 5'000ull;
inline constexpr ULONGLONG kDefaultDiagnosticsCleanupIntervalMs     = 15ull * 60ull * 1000ull;

struct DiagnosticsSettings
{
    size_t maxDiagnosticsInMemory          = kDefaultMaxDiagnosticsInMemory;
    size_t maxDiagnosticsPerFlush          = kDefaultMaxDiagnosticsPerFlush;
    size_t maxDiagnosticsLogFiles          = kDefaultMaxDiagnosticsLogFiles;
    size_t maxDiagnosticsIssueReportFiles  = kDefaultMaxDiagnosticsIssueReportFiles;
    ULONGLONG diagnosticsFlushIntervalMs   = kDefaultDiagnosticsFlushIntervalMs;
    ULONGLONG diagnosticsCleanupIntervalMs = kDefaultDiagnosticsCleanupIntervalMs;
#if defined(_DEBUG) || defined(DEBUG)
    bool infoEnabled  = true;
    bool debugEnabled = true;
#else
    bool infoEnabled  = false;
    bool debugEnabled = false;
#endif
};

struct PublishedProgressSnapshot
{
    unsigned long totalItems            = 0;
    unsigned long completedItems        = 0;
    uint64_t totalBytes                 = 0;
    uint64_t completedBytes             = 0;
    uint64_t itemTotalBytes             = 0;
    uint64_t itemCompletedBytes         = 0;
    unsigned long completedFiles        = 0;
    unsigned long completedFolders      = 0;
    uint64_t progressCallbackCount      = 0;
    uint64_t itemCompletedCallbackCount = 0;
};

struct ProcessMemorySnapshot
{
    uint64_t workingSetBytes = 0;
    uint64_t privateBytes    = 0;
};

enum class FileSystemConcurrencyMode : unsigned char
{
    Auto,
    Manual,
};

enum class ReparsePointPolicy : unsigned char
{
    Preserve,
    Skip,
};

[[nodiscard]] DiagnosticsSettings GetDiagnosticsSettingsFromSettings(const Common::Settings::Settings* settings) noexcept;
[[nodiscard]] unsigned long GetCrossFsBridgeBufferBytesFromSettings(const Common::Settings::Settings* settings) noexcept;
[[nodiscard]] uint64_t GetDefaultBandwidthLimitBytesPerSecondFromSettings(const Common::Settings::Settings* settings) noexcept;
[[nodiscard]] ReparsePointPolicy GetCopyReparsePointPolicyFromSettings(const Common::Settings::Settings& settings, const std::wstring& pluginId) noexcept;
[[nodiscard]] bool HasHighMetadataCostTransferHint(IFileSystem& fileSystem,
                                                   const std::vector<std::filesystem::path>& paths,
                                                   FileSystemOperation operationType,
                                                   FileSystemTransferEndpoint endpoint) noexcept;
[[nodiscard]] const wchar_t* OperationToString(FileSystemOperation operation) noexcept;
[[nodiscard]] bool IsCancellationStatus(HRESULT hr) noexcept;
[[nodiscard]] const wchar_t* ConcurrencyModeToString(FileSystemConcurrencyMode mode) noexcept;
[[nodiscard]] const wchar_t* StorageKindToString(uint32_t storageKind) noexcept;
[[nodiscard]] const wchar_t* DiagnosticSeverityToString(FolderWindow::FileOperationState::DiagnosticSeverity severity) noexcept;
[[nodiscard]] ProcessMemorySnapshot CaptureProcessMemorySnapshot() noexcept;
[[nodiscard]] std::wstring FormatDiagnosticHresultName(HRESULT hr) noexcept;
[[nodiscard]] std::wstring FormatDiagnosticStatusText(HRESULT hr) noexcept;
[[nodiscard]] std::wstring EscapeDiagnosticField(std::wstring_view text) noexcept;
[[nodiscard]] std::wstring EscapeDiagnosticJsonString(std::wstring_view text) noexcept;
[[nodiscard]] bool IsSameOrChildPath(std::wstring_view root, std::wstring_view candidate) noexcept;
[[nodiscard]] std::wstring_view GetPathLeaf(std::wstring_view path) noexcept;
[[nodiscard]] std::wstring JoinFolderAndLeaf(std::wstring_view folder, std::wstring_view leaf) noexcept;
[[nodiscard]] PublishedProgressSnapshot LoadPublishedProgressSnapshot(const FolderWindow::FileOperationState::Task& task) noexcept;
[[nodiscard]] bool GetAutoDismissSuccessFromSettings(const Common::Settings::Settings& settings) noexcept;
[[nodiscard]] bool GetPopupFooterOnlyFromSettings(const Common::Settings::Settings& settings) noexcept;
[[nodiscard]] bool GetPopupCompactDensityFromSettings(const Common::Settings::Settings& settings) noexcept;

void PublishDiagnosticPathSnapshotLocked(FolderWindow::FileOperationState::Task& task);
void SetAutoDismissSuccessInSettings(Common::Settings::Settings& settings, bool enabled) noexcept;
void SetPopupFooterOnlyInSettings(Common::Settings::Settings& settings, bool footerOnly) noexcept;
void SetPopupCompactDensityInSettings(Common::Settings::Settings& settings, bool compactDensity) noexcept;
void PruneFileOperationsSettingsIfDefault(Common::Settings::Settings& settings) noexcept;

void CleanupDiagnosticsFilesInDirectory(const std::filesystem::path& directory,
                                        std::wstring_view filePrefix,
                                        std::wstring_view fileExtension,
                                        size_t maxFilesToKeep) noexcept;

// The in-flight row reducers (defined in FolderWindow.FileOperations.State.cpp), declared for the deterministic stream-slot
// self-test (I63 F1).
void UpdateInFlightFileProgress(FolderWindow::FileOperationState::Task& task,
                                const void* cookieKey,
                                uint64_t progressStreamId,
                                const wchar_t* currentSourcePath,
                                uint64_t currentItemTotalBytes,
                                uint64_t currentItemCompletedBytes,
                                ULONGLONG nowTick,
                                bool discoveryOpenAtCallback) noexcept;
void RemoveInFlightFileBySourcePath(FolderWindow::FileOperationState::Task& task, const wchar_t* sourcePath) noexcept;
[[nodiscard]] std::pair<FolderWindow::FileOperationState::Task::ConflictAction, bool> WaitForConflictDecision(
    FolderWindow::FileOperationState::Task& task,
    const void* cookieKey,
    const FolderWindow::FileOperationState::Task::ConflictDecisionScope& decisionScope,
    std::optional<FileOperations::ConflictObservationReference>* observation  = nullptr,
    FolderWindow::FileOperationState::Task::ConflictAction* acceptedPolicy    = nullptr,
    FolderWindow::FileOperationState::Task::PerItemCallbackCookie* nativeItem = nullptr) noexcept;
} // namespace FolderWindowFileOperationsStateInternal
