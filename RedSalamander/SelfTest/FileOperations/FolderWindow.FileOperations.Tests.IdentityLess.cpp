// I35 S4 (Specs/Plans/Done/FileOperations_CopyMoveUxAndReliabilityReview_2026-10-11.md, section 7):
// a Local location that opens an object but exposes no file identity (the NAS of report 3) deletes it
// by name with corroboration behind one explicit consent (D-7.3); an object it cannot open is never
// deleted by name; a Delete of a leftover such a location cannot identify is handed to that consent
// instead of the touch guard, while every other touch stays refused; and owned-stage cleanup keeps its
// own budget under the synchronous-I/O cancel watch (R7.4). A delete by name root is respected by every
// task admitted after it (queued or not), a folder's facts include its last-write time, another live
// task that takes the root refuses the delete up to the moment it runs, a failed open is never treated
// as identity-less, and an archive cleanup never deletes by name (the S4 red-team fixes).

namespace
{
using IdentityLessTask                                  = FolderWindow::FileOperationState::Task;
using IdentityLessPrompt                                = IdentityLessTask::ConflictPromptState;
using IdentityLessBucket                                = IdentityLessTask::ConflictBucket;
using IdentityLessAction                                = IdentityLessTask::ConflictAction;
using IdentityLessSeverity                              = FolderWindow::FileOperationState::DiagnosticSeverity;
using IdentityLessSummary                               = FolderWindow::FileOperationState::CompletedTaskSummary;
using IdentityLessDiagnostic                            = FolderWindow::FileOperationState::TaskDiagnosticEntry;
constexpr auto kIdentityLessWait                        = std::chrono::seconds(30);
constexpr std::wstring_view kIdentityLessRecycleFailEnv = L"REDSALAMANDER_FILEOPS_RECYCLE_FAIL_PATH";
constexpr std::wstring_view kIdentityLessStageDelayRoot = L"REDSALAMANDER_FILEOPS_STAGE_CLEANUP_DELAY_ROOT";
constexpr std::wstring_view kIdentityLessStageDelayFire = L"REDSALAMANDER_FILEOPS_STAGE_CLEANUP_DELAY_FIRED";
// The Local provider's BindObject fails the no-follow open of exactly this path with ERROR_NOT_SUPPORTED.
constexpr std::wstring_view kIdentityLessBindOpenNotSupportedEnv = L"REDSALAMANDER_FILEOPS_BIND_OPEN_NOT_SUPPORTED_PATH";
// The Local provider pauses a delete by name of exactly this root between the check of its listing and the
// first deletion: it sets ENTERED to 1 and waits until RELEASE is 1.
constexpr std::wstring_view kIdentityLessByNamePauseRootEnv    = L"REDSALAMANDER_FILEOPS_BYNAME_DELETE_PAUSE_ROOT";
constexpr std::wstring_view kIdentityLessByNamePauseEnteredEnv = L"REDSALAMANDER_FILEOPS_BYNAME_DELETE_PAUSE_ENTERED";
constexpr std::wstring_view kIdentityLessByNamePauseReleaseEnv = L"REDSALAMANDER_FILEOPS_BYNAME_DELETE_PAUSE_RELEASE";
// A test-only entry budget for the listing a delete by name pins.
constexpr std::wstring_view kIdentityLessByNameEntryBudgetEnv = L"REDSALAMANDER_FILEOPS_BYNAME_ENTRY_BUDGET";
// How long the provider pause waits for RELEASE (milliseconds; the case scales it with the timeout multiplier).
constexpr std::wstring_view kIdentityLessByNamePauseTimeoutEnv = L"REDSALAMANDER_FILEOPS_BYNAME_DELETE_PAUSE_TIMEOUT_MS";
// The listing of a delete by name reports no file index (as on a redirector without id listings).
constexpr std::wstring_view kIdentityLessByNameListWithoutIndexEnv = L"REDSALAMANDER_FILEOPS_BYNAME_LIST_WITHOUT_INDEX";
// A test-only number of folders a delete by name holds at once (its tree then goes in chunks).
constexpr std::wstring_view kIdentityLessByNameHoldBudgetEnv = L"REDSALAMANDER_FILEOPS_BYNAME_HOLD_BUDGET";

struct LeftoverScanCompletionProbe final
{
    LeftoverScanCompletionProbe()                                              = default;
    LeftoverScanCompletionProbe(const LeftoverScanCompletionProbe&)            = delete;
    LeftoverScanCompletionProbe& operator=(const LeftoverScanCompletionProbe&) = delete;
    LeftoverScanCompletionProbe(LeftoverScanCompletionProbe&&)                 = delete;
    LeftoverScanCompletionProbe& operator=(LeftoverScanCompletionProbe&&)      = delete;

    std::atomic_uint32_t delivered{0u};
};

LRESULT CALLBACK LeftoverScanCompletionProbeWndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept
{
    if (message == WM_NCCREATE)
    {
        const auto* create = reinterpret_cast<const CREATESTRUCTW*>(lParam);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(create ? create->lpCreateParams : nullptr));
        InitPostedPayloadWindow(hwnd);
        return TRUE;
    }
    if (message == WndMsg::kLeftoverCleanupScanComplete)
    {
        auto* probe = reinterpret_cast<LeftoverScanCompletionProbe*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
        if (probe != nullptr)
        {
            probe->delivered.fetch_add(1u, std::memory_order_relaxed);
        }
        // This probe deliberately accepts no completion; drain the opaque token and keep the
        // message-only test window valid if a regression posts late.
        static_cast<void>(DrainPostedPayloadsForWindow(hwnd));
        return 0;
    }
    if (message == WM_NCDESTROY)
    {
        static_cast<void>(DrainPostedPayloadsForWindow(hwnd));
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
    }
    return DefWindowProcW(hwnd, message, wParam, lParam);
}

[[nodiscard]] HWND CreateLeftoverScanCompletionProbeWindow(LeftoverScanCompletionProbe& probe) noexcept
{
    static ATOM atom = 0;
    if (atom == 0)
    {
        WNDCLASSEXW windowClass{};
        windowClass.cbSize        = sizeof(windowClass);
        windowClass.lpfnWndProc   = LeftoverScanCompletionProbeWndProc;
        windowClass.hInstance     = GetModuleHandleW(nullptr);
        windowClass.lpszClassName = L"RedSalamander.SelfTest.LeftoverScanCompletionProbe";
        atom                      = RegisterClassExW(&windowClass);
        if (atom == 0 && GetLastError() != ERROR_CLASS_ALREADY_EXISTS)
        {
            return nullptr;
        }
    }
    return CreateWindowExW(
        0u, L"RedSalamander.SelfTest.LeftoverScanCompletionProbe", L"", 0u, 0, 0, 0, 0, HWND_MESSAGE, nullptr, GetModuleHandleW(nullptr), &probe);
}

[[nodiscard]] std::optional<IdentityLessSummary> FindIdentityLessSummary(FolderWindow::FileOperationState* operations, uint64_t taskId)
{
    std::vector<IdentityLessSummary> summaries;
    operations->CollectCompletedTasks(summaries);
    const auto found = std::ranges::find(summaries, taskId, &IdentityLessSummary::taskId);
    if (found == summaries.end())
        return std::nullopt;
    return *found;
}

[[nodiscard]] size_t CountIdentityLessIssues(const IdentityLessSummary& summary,
                                             std::wstring_view category,
                                             IdentityLessSeverity severity,
                                             HRESULT status) noexcept
{
    return static_cast<size_t>(std::ranges::count_if(summary.issueDiagnostics, [&](const IdentityLessDiagnostic& issue) noexcept {
        return issue.category == category && issue.severity == severity && issue.status == status;
    }));
}

// A retained user note of the task, whatever its status (a Recycle escalation note keeps the Recycle's).
[[nodiscard]] size_t CountIdentityLessNotes(const IdentityLessSummary& summary, std::wstring_view category, UINT messageId) noexcept
{
    return static_cast<size_t>(std::ranges::count_if(summary.issueDiagnostics, [&](const IdentityLessDiagnostic& issue) noexcept {
        return issue.category == category && issue.severity == IdentityLessSeverity::Info && issue.userText.messageId == messageId;
    }));
}

// Technical entries (an untyped Info such as a refused delete by name) stay in the live log only.
[[nodiscard]] size_t CountLiveIdentityLessDiagnostics(
    FolderWindow::FileOperationState* operations, uint64_t taskId, std::wstring_view category, HRESULT status, std::wstring_view messageFragment = {})
{
    std::vector<IdentityLessDiagnostic> entries;
    operations->CollectDiagnostics(entries);
    return static_cast<size_t>(std::ranges::count_if(entries,
                                                     [&](const IdentityLessDiagnostic& entry) noexcept
    {
        return entry.taskId == taskId && entry.category == category && entry.status == status &&
               (messageFragment.empty() || entry.message.find(messageFragment) != std::wstring::npos);
    }));
}

[[nodiscard]] std::wstring DescribeIdentityLessIssues(const IdentityLessSummary& summary)
{
    std::wstring text;
    for (const IdentityLessDiagnostic& issue : summary.issueDiagnostics)
    {
        if (! text.empty())
            text += L"; ";
        text += std::format(
            L"{}:{}:0x{:08X}:{}", issue.category, static_cast<unsigned int>(issue.severity), static_cast<unsigned long>(issue.status), issue.message);
    }
    return text;
}

[[nodiscard]] std::wstring DescribeIdentityLessPrompt(const std::optional<IdentityLessPrompt>& prompt)
{
    if (! prompt.has_value())
        return L"<no question>";
    std::wstring actions;
    for (size_t index = 0u; index < prompt->actionCount; ++index)
        actions += std::format(L"{}{}", index == 0u ? L"" : L",", static_cast<unsigned int>(prompt->actions[index]));
    return std::format(L"bucket={} status=0x{:08X} deferred={} actions=[{}] default={} escape={} applyToAll={} note='{}'",
                       static_cast<unsigned int>(prompt->bucket),
                       static_cast<unsigned long>(prompt->status),
                       prompt->deferredConsent,
                       actions,
                       static_cast<unsigned int>(prompt->defaultAction),
                       static_cast<unsigned int>(prompt->escapeAction),
                       prompt->applyToAllEligible,
                       prompt->consentNote);
}

// The permanent-delete card of a root deleted by name: one explicit consent, "Delete by name" or
// Cancel (the default and Escape action), nothing to skip and no Apply to all.
[[nodiscard]] bool IsByNameCard(const IdentityLessPrompt& prompt) noexcept
{
    return prompt.deferredConsent && prompt.bucket == IdentityLessBucket::PermanentDeleteByNameConfirmation && prompt.actionCount == 2u &&
           PromptHasAction(prompt, IdentityLessAction::PermanentDelete) && PromptHasAction(prompt, IdentityLessAction::Cancel) &&
           prompt.defaultAction == IdentityLessAction::Cancel && prompt.escapeAction == IdentityLessAction::Cancel && ! prompt.applyToAllEligible;
}

// A Recycle escalation to a delete by name: Cancel default, "Delete by name", Skip, and only for a
// multi-item task the explicit "Delete all remaining by name".
[[nodiscard]] bool IsByNameEscalation(const IdentityLessPrompt& prompt, bool multiItem) noexcept
{
    return prompt.deferredConsent && prompt.bucket == IdentityLessBucket::RecycleFailedByName && PromptHasAction(prompt, IdentityLessAction::PermanentDelete) &&
           PromptHasAction(prompt, IdentityLessAction::Cancel) && PromptHasAction(prompt, IdentityLessAction::Skip) &&
           PromptHasAction(prompt, IdentityLessAction::PermanentDeleteAll) == multiItem && ! PromptHasAction(prompt, IdentityLessAction::SkipAll) &&
           prompt.defaultAction == IdentityLessAction::Cancel && ! prompt.applyToAllEligible;
}

[[nodiscard]] bool HasStageLeafIn(const std::filesystem::path& folder) noexcept
{
    std::error_code error;
    for (std::filesystem::directory_iterator entry(folder, error), end; ! error && entry != end; entry.increment(error))
    {
        if (FileOperationArtifacts::HasPossibleArtifactName(entry->path().filename().native()))
            return true;
    }
    return false;
}

// Owns what an identity-less case changes (auto-accept, prompt override, queue mode, injections,
// pause points, settings) and the records of the tasks it starts.
class IdentityLessCaseScope final
{
public:
    IdentityLessCaseScope(SelfTestState& state, FolderWindow::FileOperationState* operations) noexcept : _state(state), _operations(operations)
    {
        auto& settings      = EnsureFileOperationsSettingsForSelfTest();
        _verify             = settings.verifyAfterCopy;
        _infoEnabled        = settings.diagnosticsInfoEnabled;
        _diagnosticCapacity = settings.maxDiagnosticsInMemory;
        _autoAccept         = HostGetAutoAcceptPrompts();
        _autoDismiss        = operations->GetAutoDismissSuccess();
        _queueMode          = operations->GetQueueNewTasks();
        _originalPopup      = operations->GetPopupHwndForSelfTest();
        _promptOverride     = HostGetTestPromptResultOverride();
        // Admission auto-accept would answer the by-name consent (permanentDeleteTestOverride).
        HostSetAutoAcceptPrompts(false);
        HostClearTestPromptResultOverride();
        settings.diagnosticsInfoEnabled = true;
        // These cases inspect technical Information notes, not UI retention. Earlier
        // families may fill the bounded reservoir with actionable rows, which correctly
        // evict a new technical note even though it was written to the audit log.
        // Keep a bounded case-local budget; restore it after removing only our tasks.
        settings.maxDiagnosticsInMemory = std::max(settings.maxDiagnosticsInMemory.value_or(0u), 65'536u);
        operations->SetAutoDismissSuccess(false);
        operations->ApplyQueueMode(false);
    }
    IdentityLessCaseScope(const IdentityLessCaseScope&)            = delete;
    IdentityLessCaseScope& operator=(const IdentityLessCaseScope&) = delete;
    ~IdentityLessCaseScope()
    {
        ReleaseFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest();
        SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(false);
        ReleaseFileOpsPermanentDeleteBeforeRecheckPauseForSelfTest();
        SetFileOpsPermanentDeleteBeforeRecheckPauseForSelfTest(false);
        ReleaseFileOpsLiveOutputPublishedPauseForSelfTest();
        SetFileOpsLiveOutputPublishedPauseForSelfTest(false);
        // Released first: a delete paused by the provider seam must not outlive the case.
        static_cast<void>(SetEnvironmentVariableW(kIdentityLessByNamePauseReleaseEnv.data(), L"1"));
        for (const std::wstring_view name : {kSelfTestEnvBindIdentityUnsupportedPath,
                                             kIdentityLessRecycleFailEnv,
                                             kIdentityLessStageDelayRoot,
                                             kIdentityLessStageDelayFire,
                                             kIdentityLessBindOpenNotSupportedEnv,
                                             kIdentityLessByNamePauseRootEnv,
                                             kIdentityLessByNamePauseTimeoutEnv,
                                             kIdentityLessByNameListWithoutIndexEnv,
                                             kIdentityLessByNameHoldBudgetEnv,
                                             kIdentityLessByNameEntryBudgetEnv})
            static_cast<void>(SetEnvironmentVariableW(name.data(), nullptr));
        const bool quiet = CancelOutstandingSelfTestOperations(_operations);
        if (quiet)
        {
            for (const uint64_t taskId : _tasks)
            {
                _operations->DismissCompletedTask(taskId);
                _operations->DebugRemoveDiagnosticsForTask(taskId);
                _state.completedTasks.erase(taskId);
            }
        }
        auto& settings                  = EnsureFileOperationsSettingsForSelfTest();
        settings.verifyAfterCopy        = _verify;
        settings.diagnosticsInfoEnabled = _infoEnabled;
        settings.maxDiagnosticsInMemory = _diagnosticCapacity;
        _operations->ApplyQueueMode(_queueMode);
        _operations->SetAutoDismissSuccess(_autoDismiss);
        HostSetAutoAcceptPrompts(_autoAccept);
        if (_promptOverride == HOST_PROMPT_RESULT_NONE)
            HostClearTestPromptResultOverride();
        else
            HostSetTestPromptResultOverride(_promptOverride);
        static_cast<void>(_operations->DebugFlushPendingSettingsSaveForSelfTest(5'000u));
        if (quiet && ! _originalPopup && _operations->GetPopupHwndForSelfTest())
            _operations->DebugResetPopupForSelfTest();
    }

    // Every path at or below `location` binds as a redirector without FileIdInfo does (Unsupported).
    [[nodiscard]] static bool MakeIdentityLess(const std::filesystem::path& location) noexcept
    {
        return SetEnvironmentVariableW(kSelfTestEnvBindIdentityUnsupportedPath.data(), location.c_str()) != FALSE;
    }

    // Starts a Delete; `admissionAnswer` answers a host prompt at admission (the touch guard's) and
    // `waitForOthers` queues it behind running tasks as the Queue execution mode does.
    [[nodiscard]] std::optional<uint64_t> StartDelete(std::vector<std::filesystem::path> paths,
                                                      bool recycle,
                                                      HostPromptResult admissionAnswer = HOST_PROMPT_RESULT_NONE,
                                                      bool waitForOthers               = false)
    {
        if (admissionAnswer != HOST_PROMPT_RESULT_NONE)
            HostSetTestPromptResultOverride(admissionAnswer);
        const auto admitted = StartFileOperationAndGetId(_operations,
                                                         FILESYSTEM_DELETE,
                                                         FolderWindow::Pane::Left,
                                                         std::nullopt,
                                                         _state.fsLocal,
                                                         std::move(paths),
                                                         {},
                                                         // As the pane's Delete: recursive, to the Recycle Bin or not.
                                                         recycle ? static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_USE_RECYCLE_BIN)
                                                                 : FILESYSTEM_FLAG_RECURSIVE,
                                                         waitForOthers,
                                                         0u,
                                                         FolderWindow::FileOperationState::ExecutionMode::PerItem);
        HostClearTestPromptResultOverride();
        if (admitted.has_value())
            _tasks.push_back(admitted.value());
        return admitted;
    }

    void Track(uint64_t taskId)
    {
        _tasks.push_back(taskId);
    }

    // The task's actionable question, or nothing once it ended or the wait ran out. A question this scope
    // already answered stays published until the worker takes the answer; it is never returned again.
    using CompletionDeadline = std::optional<std::chrono::steady_clock::time_point>;

    // A supplied absolute deadline is shared by every post-consent wait. Other cases retain their original scaled wait.
    [[nodiscard]] static std::optional<std::chrono::milliseconds> WaitBudget(CompletionDeadline deadline) noexcept
    {
        if (! deadline.has_value())
            return SelfTest::Scale(kIdentityLessWait);
        const auto remaining = deadline.value() - std::chrono::steady_clock::now();
        if (remaining <= std::chrono::steady_clock::duration::zero())
            return std::nullopt;
        return std::chrono::ceil<std::chrono::milliseconds>(remaining);
    }

    [[nodiscard]] std::optional<IdentityLessPrompt> WaitForQuestion(uint64_t taskId, std::wstring_view what, CompletionDeadline deadline = std::nullopt)
    {
        const auto budget = WaitBudget(deadline);
        if (! budget.has_value())
            return std::nullopt;
        std::optional<IdentityLessPrompt> prompt;
        static_cast<void>(RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            prompt          = TryGetConflictPromptCopy(_operations->FindTask(taskId));
            const auto seen = _answeredGenerations.find(taskId);
            if (prompt.has_value() && seen != _answeredGenerations.end() && seen->second == prompt->generation)
                prompt.reset();
            return prompt.has_value() || _state.completedTasks.contains(taskId);
        },
            {.timeout = budget.value(), .operationName = what}));
        return deadline.has_value() && std::chrono::steady_clock::now() >= deadline.value() ? std::nullopt : prompt;
    }

    // Answers as the card does: an action under More is submitted with its overflow placement and no
    // Apply-to-all state; a direct action (Delete all remaining by name is one, I63 D-6) as published.
    [[nodiscard]] bool Answer(uint64_t taskId, const IdentityLessPrompt& prompt, IdentityLessAction action) noexcept
    {
        IdentityLessTask* const task = _operations->FindTask(taskId);
        const auto overflowEnd =
            prompt.overflowActions.begin() + static_cast<std::ptrdiff_t>(std::min(prompt.overflowActionCount, prompt.overflowActions.size()));
        const bool overflow = std::find(prompt.overflowActions.begin(), overflowEnd, action) != overflowEnd;
        const bool accepted = task != nullptr && task->SubmitConflictDecision(prompt.generation,
                                                                              action,
                                                                              overflow ? std::nullopt : std::optional<bool>(false),
                                                                              overflow ? FileOperations::ConflictActionPlacement::Overflow
                                                                                       : FileOperations::ConflictActionPlacement::Published);
        if (accepted)
            _answeredGenerations.insert_or_assign(taskId, prompt.generation);
        return accepted;
    }

    // The task's end, or nothing when it did not end in time.
    [[nodiscard]] const CompletedTaskInfo* WaitForEnd(uint64_t taskId, std::wstring_view what, CompletionDeadline deadline = std::nullopt)
    {
        const auto budget = WaitBudget(deadline);
        if (! budget.has_value())
            return nullptr;
        const auto ended = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
            return _state.completedTasks.contains(taskId) && _operations->FindTask(taskId) == nullptr;
        }, {.timeout = budget.value(), .operationName = what});
        const auto found = _state.completedTasks.find(taskId);
        return ended.conditionMet && (! deadline.has_value() || std::chrono::steady_clock::now() < deadline.value()) && found != _state.completedTasks.end()
                   ? &found->second
                   : nullptr;
    }

    // Whether the task is waiting to enter its operation (its queue place, an overlap edge or the interlock).
    [[nodiscard]] bool WaitUntilWaitingToEnter(uint64_t taskId, std::wstring_view what)
    {
        const auto waiting = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            IdentityLessTask* const task = _operations->FindTask(taskId);
            return (task != nullptr && task->IsWaitingInQueue()) || _state.completedTasks.contains(taskId);
        },
            {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = what});
        IdentityLessTask* const task = _operations->FindTask(taskId);
        return waiting.conditionMet && task != nullptr && task->IsWaitingInQueue() && ! _state.completedTasks.contains(taskId);
    }

    [[nodiscard]] bool WaitForAutomaticOverlap(uint64_t taskId, uint64_t predecessorId, std::wstring_view what)
    {
        const auto waiting = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* task = _operations->FindTask(taskId);
            return TryGetConflictPromptCopy(task).has_value() || _state.completedTasks.contains(taskId) ||
                   IsWaitingBehindForSelfTest(task, _operations->FindTask(predecessorId));
        },
            {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = what});
        auto* task = _operations->FindTask(taskId);
        return waiting.conditionMet && ! TryGetConflictPromptCopy(task).has_value() && IsWaitingBehindForSelfTest(task, _operations->FindTask(predecessorId));
    }

    // Ends a task that may still ask questions (a refused item asks what to do next): each one is
    // answered Cancel and recorded in `asked`.
    [[nodiscard]] const CompletedTaskInfo* CancelQuestionsUntilEnd(uint64_t taskId,
                                                                   std::wstring_view what,
                                                                   std::vector<IdentityLessPrompt>* asked = nullptr,
                                                                   CompletionDeadline deadline            = std::nullopt)
    {
        for (size_t round = 0u; round < 4u; ++round)
        {
            const auto question = WaitForQuestion(taskId, what, deadline);
            if (! question.has_value())
                break;
            if (asked != nullptr)
                asked->push_back(question.value());
            if (! Answer(taskId, question.value(), IdentityLessAction::Cancel))
                break;
            const auto budget = WaitBudget(deadline);
            if (! budget.has_value())
                return nullptr;
            static_cast<void>(RedSalamander::TestSupport::PumpMessagesUntil(
                [&]() noexcept
            {
                const auto next = TryGetConflictPromptCopy(_operations->FindTask(taskId));
                return ! next.has_value() || next->generation != question->generation || _state.completedTasks.contains(taskId);
            },
                {.timeout = budget.value(), .operationName = what}));
        }
        return WaitForEnd(taskId, what, deadline);
    }

private:
    SelfTestState& _state;
    FolderWindow::FileOperationState* _operations = nullptr;
    std::vector<uint64_t> _tasks;
    std::unordered_map<uint64_t, uint64_t> _answeredGenerations; // task id -> generation of its last answered question
    std::optional<uint32_t> _diagnosticCapacity;
    HWND _originalPopup              = nullptr;
    HostPromptResult _promptOverride = HOST_PROMPT_RESULT_NONE;
    bool _verify                     = false;
    bool _infoEnabled                = true;
    bool _autoAccept                 = false;
    bool _autoDismiss                = false;
    bool _queueMode                  = false;
};

[[nodiscard]] bool RunFileOpsLeftoverPermanentConsentChecks(SelfTestState& state, std::wstring& failure)
{
    using namespace std::chrono_literals;
    using State     = FolderWindow::FileOperationState;
    const auto fail = [&](std::wstring_view reason)
    {
        failure = reason;
        return false;
    };
    const auto root       = state.tempRoot / L"leftover-permanent-consent";
    const auto stage      = root / L"stage.bin.00112233445566778899aabbccddeeff_0.rs-tmp";
    const auto backup     = root / L"backup.bin.00112233445566778899aabbccddeeff.rs-bak";
    const auto savedStage = root / L"saved.bin";
    if (! state.fileOps || ! state.fsLocal || ! RecreateEmptyDirectory(root) || ! WriteFilledTestFile(stage, 4096u, 0x61u) ||
        ! WriteFilledTestFile(backup, 8192u, 0x62u))
        return fail(L"Exact Local cleanup fixtures are unavailable.");

    IdentityLessCaseScope scope(state, state.fileOps);
    const auto releasePause = wil::scope_exit([]() noexcept
    {
        ReleaseFileOpsPermanentDeleteBeforeBindPauseForSelfTest();
        SetFileOpsPermanentDeleteBeforeBindPauseForSelfTest(false);
    });
    const auto admit        = [&]() -> std::optional<uint64_t>
    {
        // A regression that opens the old modal cancels without desktop input.
        HostResetTestPromptRequestCount();
        HostQueueTestPromptResults({HOST_PROMPT_RESULT_CANCEL});
        const auto clearAnswers = wil::scope_exit([]() noexcept { HostClearTestPromptResultQueue(); });
        uint64_t id             = 0u;
        const HRESULT hr        = state.fileOps->AdmitOperation(FILESYSTEM_DELETE,
                                                                FolderWindow::Pane::Left,
                                                                std::nullopt,
                                                                state.fsLocal,
                                                                {stage, backup},
                                                                {},
                                                                FILESYSTEM_FLAG_RECURSIVE,
                                                                false,
                                                                0u,
                                                                State::ExecutionMode::PerItem,
                                                                true,
                                                                nullptr,
                                                                &id,
                                                                {},
                                                                {},
                                                                L"builtin/file-system",
                                                                {},
                                                                std::nullopt,
                                                                FileOperations::DeleteOrigin::LeftoverCleanup);
        if (id != 0u)
            scope.Track(id);
        return hr == S_OK && id != 0u && HostGetTestPromptRequestCount() == 0u ? std::optional(id) : std::nullopt;
    };
    const std::wstring note = LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_POSSIBLE_LEFTOVER);
    for (const auto action : {IdentityLessAction::Cancel, IdentityLessAction::PermanentDelete})
    {
        const auto task = admit();
        if (! task)
            return fail(L"Exact cleanup failed admission or opened a separate modal.");

        const auto prompt = scope.WaitForQuestion(task.value(), L"combined leftover consent");
        if (! prompt || ! prompt->deferredConsent || prompt->bucket != IdentityLessBucket::PermanentDeleteConfirmation || prompt->actionCount != 2u ||
            prompt->defaultAction != IdentityLessAction::Cancel || prompt->escapeAction != IdentityLessAction::Cancel || prompt->applyToAllEligible ||
            note.empty() || prompt->consentNote.find(note) == std::wstring::npos || ! FileSizeEquals(stage, 4096u) || ! FileSizeEquals(backup, 8192u) ||
            ! scope.Answer(task.value(), prompt.value(), action))
            return fail(
                std::format(L"The confirm card did not disclose both risks before touching the checked objects: {}.", DescribeIdentityLessPrompt(prompt)));

        std::vector<IdentityLessPrompt> extraQuestions;
        const auto* finished = scope.CancelQuestionsUntilEnd(task.value(), L"leftover consent outcome", &extraQuestions);
        const bool canceled  = action == IdentityLessAction::Cancel;
        const bool filesMatch =
            canceled ? FileSizeEquals(stage, 4096u) && FileSizeEquals(backup, 8192u)
                     : GetFileAttributesW(stage.c_str()) == INVALID_FILE_ATTRIBUTES && GetFileAttributesW(backup.c_str()) == INVALID_FILE_ATTRIBUTES;
        if (! finished || finished->hr != (canceled ? HRESULT_FROM_WIN32(ERROR_CANCELLED) : S_OK) || ! extraQuestions.empty() || ! filesMatch ||
            HostGetTestPromptRequestCount() != 0u)
            return fail(L"Combined cleanup produced a second question or changed the wrong files.");
    }

    if (! WriteFilledTestFile(stage, 4096u, 0x63u) || ! WriteFilledTestFile(backup, 8192u, 0x64u))
        return fail(L"The changed-selection fixtures could not be recreated.");

    SetFileOpsPermanentDeleteBeforeBindPauseForSelfTest(true);
    const auto task      = admit();
    const auto beforePin = RedSalamander::TestSupport::PumpMessagesUntil([]() noexcept { return HasFileOpsPermanentDeleteBeforeBindPauseEnteredForSelfTest(); },
                                                                         {.timeout = SelfTest::Scale(5000ms), .operationName = L"leftovers before exact pin"});
    if (! task || ! beforePin.conditionMet || MoveFileExW(stage.c_str(), savedStage.c_str(), 0u) == FALSE || ! WriteFilledTestFile(stage, 1024u, 0x65u))
        return fail(L"The checked name could not be replaced before the worker pinned it.");

    ReleaseFileOpsPermanentDeleteBeforeBindPauseForSelfTest();
    SetFileOpsPermanentDeleteBeforeBindPauseForSelfTest(false);
    std::vector<IdentityLessPrompt> extraQuestions;
    const auto* finished         = scope.CancelQuestionsUntilEnd(task.value(), L"changed leftover refusal", &extraQuestions);
    const bool refusedBoth       = finished && finished->sourceItemResults.size() == 2u &&
                                   std::ranges::all_of(finished->sourceItemResults,
                                                       [](const auto& result) noexcept
    {
        return result && result->status == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) && result->completion == FileOperations::ItemCompletion::Failed &&
               result->publication == FileOperations::PublicationState::NotAttempted &&
               result->sourceDisposition == FileOperations::SourceDisposition::Retained;
    });
    const bool stagePreserved    = FileSizeEquals(stage, 1024u);
    const bool originalPreserved = FileSizeEquals(savedStage, 4096u);
    const bool backupPreserved   = FileSizeEquals(backup, 8192u);
    const auto modalCount        = HostGetTestPromptRequestCount();
    if (! refusedBoth || ! extraQuestions.empty() || ! stagePreserved || ! originalPreserved || ! backupPreserved || modalCount != 0u)
        return fail(std::format(L"Changed cleanup finish=0x{:08X} exact refusal={} card questions={} modal questions={} replacement={} original={} sibling={}.",
                                static_cast<unsigned long>(finished ? finished->hr : E_PENDING),
                                refusedBoth,
                                extraQuestions.size(),
                                modalCount,
                                stagePreserved,
                                originalPreserved,
                                backupPreserved));

    AppendLog(L"Exact leftover cleanup used one card, preserved both objects on Cancel, and refused a changed selection before consent.");
    return true;
}

// A running task T (a Recycle the Recycle Bin refuses, waiting on its question, on a drive-letter path that
// shares no identity domain with the loopback share) and a delete by name D of `target`, answered and
// waiting behind T in the queue (queue mode on).
struct QueuedByNameDelete final
{
    uint64_t running = 0u;
    IdentityLessPrompt runningQuestion{};
    uint64_t deletion = 0u;
};

// Empty when the fixture is in place, else why not.
[[nodiscard]] std::wstring StartQueuedByNameDelete(IdentityLessCaseScope& scope,
                                                   const std::filesystem::path& hold,
                                                   const std::filesystem::path& target,
                                                   QueuedByNameDelete& out)
{
    out = {};
    if (SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), hold.c_str()) == FALSE)
        return L"the Recycle failure injection could not be armed";
    const auto running = scope.StartDelete({hold}, true, HOST_PROMPT_RESULT_NONE, true);
    if (! running.has_value())
        return L"the running task was not admitted";
    const auto runningQuestion = scope.WaitForQuestion(running.value(), L"queued delete running task");
    if (! runningQuestion.has_value() || runningQuestion->bucket != IdentityLessBucket::RecycleFailed)
        return std::format(L"the running task did not wait on its Recycle question: {}", DescribeIdentityLessPrompt(runningQuestion));
    out.running         = running.value();
    out.runningQuestion = runningQuestion.value();
    const auto deletion = scope.StartDelete({target}, false, HOST_PROMPT_RESULT_NONE, true);
    if (! deletion.has_value())
        return L"the delete by name was not admitted";
    out.deletion    = deletion.value();
    const auto card = scope.WaitForQuestion(out.deletion, L"queued delete card");
    if (! card.has_value() || ! IsByNameCard(card.value()) || ! scope.Answer(out.deletion, card.value(), IdentityLessAction::PermanentDelete))
        return std::format(L"the delete by name did not ask its card: {}", DescribeIdentityLessPrompt(card));
    if (! scope.WaitUntilWaitingToEnter(out.deletion, L"queued delete in the queue"))
        return L"the delete by name did not wait behind the running task";
    return {};
}

// Ends T (Cancel on its question), then lets D run to its end; D's questions are answered Cancel.
[[nodiscard]] const CompletedTaskInfo* FinishQueuedByNameDelete(IdentityLessCaseScope& scope,
                                                                const QueuedByNameDelete& fixture,
                                                                std::vector<IdentityLessPrompt>* deleteQuestions = nullptr)
{
    if (! scope.Answer(fixture.running, fixture.runningQuestion, IdentityLessAction::Cancel) ||
        scope.WaitForEnd(fixture.running, L"queued delete running task end") == nullptr)
        return nullptr;
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), nullptr));
    return scope.CancelQuestionsUntilEnd(fixture.deletion, L"queued delete end", deleteQuestions);
}

// Opens the file the way another program holding it for reading does: no write or delete sharing.
[[nodiscard]] wil::unique_hfile HoldForReadingOnly(const std::filesystem::path& file) noexcept
{
    return wil::unique_hfile(
        CreateFileW(file.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS, nullptr));
}

[[nodiscard]] bool AppendIdentityLessBytes(const std::filesystem::path& file, size_t bytes) noexcept
{
    wil::unique_hfile handle(
        CreateFileW(file.c_str(), FILE_APPEND_DATA, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, 0u, nullptr));
    const std::string payload(bytes, 'g');
    DWORD written = 0u;
    return handle && WriteFile(handle.get(), payload.data(), static_cast<DWORD>(payload.size()), &written, nullptr) != FALSE &&
           written == static_cast<DWORD>(payload.size());
}

// Moves the last-write time one hour back without changing the size.
[[nodiscard]] bool ShiftIdentityLessLastWrite(const std::filesystem::path& file) noexcept
{
    wil::unique_hfile handle(CreateFileW(file.c_str(),
                                         FILE_READ_ATTRIBUTES | FILE_WRITE_ATTRIBUTES,
                                         FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                         nullptr,
                                         OPEN_EXISTING,
                                         0u,
                                         nullptr));
    FILETIME creation{};
    FILETIME access{};
    FILETIME write{};
    if (! handle || GetFileTime(handle.get(), &creation, &access, &write) == FALSE)
        return false;
    ULARGE_INTEGER ticks{};
    ticks.LowPart  = write.dwLowDateTime;
    ticks.HighPart = write.dwHighDateTime;
    ticks.QuadPart -= 36'000'000'000ull;
    write.dwLowDateTime  = ticks.LowPart;
    write.dwHighDateTime = ticks.HighPart;
    return SetFileTime(handle.get(), nullptr, nullptr, &write) != FALSE;
}
} // namespace

// R7.3 (D-7.3), plan 7.3 `Delete_IdentityLessLocationByName`: on the loopback alias with the bind
// injection active (the drive-letter spelling when the share is unreachable), a permanent Delete asks
// one "Delete by name" consent; Cancel deletes nothing, Delete by name removes the item and records it
// as by name; a size or last-write change after the answer refuses with ERROR_REVISION_MISMATCH and
// deletes nothing; a planted leftover is handed to that consent (no guard prompt, the leftover warning
// in the consent); a Recycle the location refuses escalates to the same route behind its own consent.
[[nodiscard]] bool RunDeleteIdentityLessLocationByNameChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Identity-less delete by name: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-by-name";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    // Fixtures are written and checked through the drive letter; the operations run on `location`.
    const bool viaAlias                  = uncStatus == LoopbackShareStatus::Reachable;
    const std::filesystem::path location = viaAlias ? LoopbackShareAlias(root) : root;
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");
    AppendLog(std::format(L"Identity-less delete by name: running on {} ('{}').", viaAlias ? L"the loopback alias" : L"the drive letter", location.native()));

    const std::wstring checkedNote  = LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_BY_NAME_CHECKED);
    const std::wstring leftoverNote = LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_POSSIBLE_LEFTOVER);
    const std::wstring byNameLabel  = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_BTN_DELETE_BY_NAME);
    const std::wstring allLabel     = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_BTN_DELETE_ALL_BY_NAME);
    if (checkedNote.empty() || leftoverNote.empty() || byNameLabel.empty() || allLabel.empty() ||
        FileOperations::FormatConflictActionLabel(
            IdentityLessAction::PermanentDelete, IdentityLessBucket::PermanentDeleteByNameConfirmation, FILESYSTEM_DELETE) != byNameLabel ||
        FileOperations::FormatConflictActionLabel(IdentityLessAction::PermanentDelete, IdentityLessBucket::RecycleFailedByName, FILESYSTEM_DELETE) !=
            byNameLabel ||
        FileOperations::FormatConflictActionLabel(IdentityLessAction::PermanentDeleteAll, IdentityLessBucket::RecycleFailedByName, FILESYSTEM_DELETE) !=
            allLabel)
        return reject(L"the by-name consent texts or action labels are missing");

    // 1. Cancel on the one by-name consent deletes nothing, and no touch-guard prompt was asked.
    const std::filesystem::path plain = root / L"plain.bin";
    if (! WriteFilledTestFile(plain, 4096u, 0x5Au))
        return reject(L"plain fixture unavailable");
    HostResetTestPromptRequestCount();
    const auto canceledTask = scope.StartDelete({location / plain.filename()}, false);
    if (! canceledTask.has_value())
        return reject(L"the by-name Delete was not admitted");
    const auto cancelCard = scope.WaitForQuestion(canceledTask.value(), L"identity-less cancel card");
    if (! cancelCard.has_value() || ! IsByNameCard(cancelCard.value()) || cancelCard->consentNote.find(checkedNote) == std::wstring::npos ||
        cancelCard->consentNote.find(leftoverNote) != std::wstring::npos)
        return reject(std::format(L"the by-name card contract does not hold: {}", DescribeIdentityLessPrompt(cancelCard)));
    if (! scope.Answer(canceledTask.value(), cancelCard.value(), IdentityLessAction::Cancel))
        return reject(L"Cancel on the by-name card was rejected");
    const CompletedTaskInfo* canceled = scope.WaitForEnd(canceledTask.value(), L"identity-less canceled Delete");
    if (canceled == nullptr || canceled->hr != HRESULT_FROM_WIN32(ERROR_CANCELLED) || ! FileSizeEquals(plain, 4096u) || HostGetTestPromptRequestCount() != 0u)
        return reject(std::format(L"Cancel on the by-name card did not leave the file: hr=0x{:08X} exists={} prompts={}",
                                  canceled != nullptr ? static_cast<unsigned long>(canceled->hr) : 0ul,
                                  std::filesystem::exists(plain),
                                  HostGetTestPromptRequestCount()));

    // 2. "Delete by name" removes it; the task records one by-name note and counts no problem.
    const auto removedTask = scope.StartDelete({location / plain.filename()}, false);
    if (! removedTask.has_value())
        return reject(L"the second by-name Delete was not admitted");
    const auto removeCard = scope.WaitForQuestion(removedTask.value(), L"identity-less delete card");
    if (! removeCard.has_value() || ! IsByNameCard(removeCard.value()) ||
        ! scope.Answer(removedTask.value(), removeCard.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"Delete by name could not be answered: {}", DescribeIdentityLessPrompt(removeCard)));
    const CompletedTaskInfo* removed = scope.WaitForEnd(removedTask.value(), L"identity-less Delete by name");
    const auto removedSummary        = FindIdentityLessSummary(operations, removedTask.value());
    if (removed == nullptr || removed->hr != S_OK || std::filesystem::exists(plain) || ! removedSummary.has_value() || removedSummary->warningCount != 0u ||
        removedSummary->errorCount != 0u ||
        CountIdentityLessIssues(removedSummary.value(), L"delete.permanent.byName", IdentityLessSeverity::Info, S_OK) != 1u ||
        ! std::ranges::any_of(removedSummary->issueDiagnostics,
                              [](const IdentityLessDiagnostic& issue) noexcept { return issue.userText.messageId == IDS_FILEOPS_NOTE_DELETED_BY_NAME; }))
        return reject(std::format(L"Delete by name did not remove the file with one by-name note: hr=0x{:08X} exists={} issues=[{}]",
                                  removed != nullptr ? static_cast<unsigned long>(removed->hr) : 0ul,
                                  std::filesystem::exists(plain),
                                  removedSummary.has_value() ? DescribeIdentityLessIssues(removedSummary.value()) : std::wstring(L"<no summary>")));

    // 3. A size change after the answer, on the handle that deletes: ERROR_REVISION_MISMATCH, nothing deleted.
    const std::filesystem::path grown = root / L"grown.bin";
    if (! WriteFilledTestFile(grown, 4096u, 0x11u))
        return reject(L"size-change fixture unavailable");
    SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(true);
    const auto grownTask = scope.StartDelete({location / grown.filename()}, false);
    if (! grownTask.has_value())
        return reject(L"the size-change Delete was not admitted");
    const auto grownCard = scope.WaitForQuestion(grownTask.value(), L"identity-less size-change card");
    if (! grownCard.has_value() || ! IsByNameCard(grownCard.value()) ||
        ! scope.Answer(grownTask.value(), grownCard.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the size-change card could not be answered: {}", DescribeIdentityLessPrompt(grownCard)));
    const auto paused = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest() || state.completedTasks.contains(grownTask.value());
    }, {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"identity-less size-change pause"});
    const bool grewInWindow =
        paused.conditionMet && HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest() && AppendIdentityLessBytes(grown, 16u);
    ReleaseFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest();
    SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(false);
    if (! grewInWindow)
        return reject(L"the size could not be changed between the answer and the delete");
    // The refused item asks what to do next (its known non-commit); Cancel ends the task.
    const auto refusedQuestion = scope.WaitForQuestion(grownTask.value(), L"identity-less size-change refusal");
    if (refusedQuestion.has_value() && (refusedQuestion->status != HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) ||
                                        PromptHasAction(refusedQuestion.value(), IdentityLessAction::PermanentDelete) ||
                                        ! scope.Answer(grownTask.value(), refusedQuestion.value(), IdentityLessAction::Cancel)))
        return reject(std::format(L"the refused delete by name asked the wrong question: {}", DescribeIdentityLessPrompt(refusedQuestion)));
    const CompletedTaskInfo* grownEnd = scope.WaitForEnd(grownTask.value(), L"identity-less size-change Delete");
    const auto grownSummary           = FindIdentityLessSummary(operations, grownTask.value());
    // The refusal names both results: the open succeeded and the compared facts differed.
    const std::wstring mismatchText =
        std::format(L"openHr=0x00000000 identityHr=0x{:08X}", static_cast<unsigned long>(HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH)));
    const size_t refusals =
        CountLiveIdentityLessDiagnostics(operations, grownTask.value(), L"delete.permanent.byName", HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH), mismatchText);
    if (grownEnd == nullptr || SUCCEEDED(grownEnd->hr) || ! FileSizeEquals(grown, 4096u + 16u) || ! grownSummary.has_value() || refusals != 1u ||
        CountIdentityLessNotes(grownSummary.value(), L"delete.permanent.byName", IDS_FILEOPS_NOTE_DELETED_BY_NAME) != 0u)
        return reject(std::format(L"a size change after the answer was not refused with nothing deleted: hr=0x{:08X} exists={} refusals={} issues=[{}]",
                                  grownEnd != nullptr ? static_cast<unsigned long>(grownEnd->hr) : 0ul,
                                  std::filesystem::exists(grown),
                                  refusals,
                                  grownSummary.has_value() ? DescribeIdentityLessIssues(grownSummary.value()) : std::wstring(L"<no summary>")));

    // 4. A last-write change while the card waits: the re-check after the answer refuses, nothing deleted.
    const std::filesystem::path touched = root / L"touched.bin";
    if (! WriteFilledTestFile(touched, 4096u, 0x22u))
        return reject(L"last-write fixture unavailable");
    const auto touchedTask = scope.StartDelete({location / touched.filename()}, false);
    if (! touchedTask.has_value())
        return reject(L"the last-write Delete was not admitted");
    const auto touchedCard = scope.WaitForQuestion(touchedTask.value(), L"identity-less last-write card");
    if (! touchedCard.has_value() || ! IsByNameCard(touchedCard.value()) || ! ShiftIdentityLessLastWrite(touched) ||
        ! scope.Answer(touchedTask.value(), touchedCard.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the last-write card could not be answered after the change: {}", DescribeIdentityLessPrompt(touchedCard)));
    const CompletedTaskInfo* touchedEnd = scope.WaitForEnd(touchedTask.value(), L"identity-less last-write Delete");
    const auto touchedSummary           = FindIdentityLessSummary(operations, touchedTask.value());
    if (touchedEnd == nullptr || touchedEnd->hr != HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) || ! FileSizeEquals(touched, 4096u) ||
        ! touchedSummary.has_value() ||
        CountIdentityLessIssues(
            touchedSummary.value(), L"delete.confirmation.identityChanged", IdentityLessSeverity::Error, HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH)) != 1u)
        return reject(std::format(L"a last-write change before the answer was not refused: hr=0x{:08X} exists={} issues=[{}]",
                                  touchedEnd != nullptr ? static_cast<unsigned long>(touchedEnd->hr) : 0ul,
                                  std::filesystem::exists(touched),
                                  touchedSummary.has_value() ? DescribeIdentityLessIssues(touchedSummary.value()) : std::wstring(L"<no summary>")));

    // 5. A planted leftover goes to the same consent: no touch-guard prompt, the leftover warning in it.
    const std::filesystem::path leftover = root / L"movie.mkv.9d380e53676eab4315ae57f418f5049d_0.rs-tmp";
    if (! WriteFilledTestFile(leftover, 8192u, 0x33u))
        return reject(L"leftover fixture unavailable");
    HostResetTestPromptRequestCount();
    const auto leftoverTask = scope.StartDelete({location / leftover.filename()}, false);
    if (! leftoverTask.has_value() || HostGetTestPromptRequestCount() != 0u)
        return reject(std::format(
            L"the leftover Delete was refused or asked the touch guard: admitted={} prompts={}", leftoverTask.has_value(), HostGetTestPromptRequestCount()));
    const auto leftoverCard = scope.WaitForQuestion(leftoverTask.value(), L"identity-less leftover card");
    if (! leftoverCard.has_value() || ! IsByNameCard(leftoverCard.value()) || leftoverCard->consentNote.find(checkedNote) == std::wstring::npos ||
        leftoverCard->consentNote.find(leftoverNote) == std::wstring::npos ||
        ! scope.Answer(leftoverTask.value(), leftoverCard.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the leftover card did not carry the leftover warning: {}", DescribeIdentityLessPrompt(leftoverCard)));
    const CompletedTaskInfo* leftoverEnd = scope.WaitForEnd(leftoverTask.value(), L"identity-less leftover Delete");
    if (leftoverEnd == nullptr || leftoverEnd->hr != S_OK || std::filesystem::exists(leftover) || HostGetTestPromptRequestCount() != 0u)
        return reject(std::format(L"the leftover was not deleted by name: hr=0x{:08X} exists={}",
                                  leftoverEnd != nullptr ? static_cast<unsigned long>(leftoverEnd->hr) : 0ul,
                                  std::filesystem::exists(leftover)));

    // 6. A refused Recycle escalates by name behind its own consent (one item: no "Delete all remaining").
    const std::filesystem::path recycled = root / L"recycled.bin";
    if (! WriteFilledTestFile(recycled, 4096u, 0x44u) ||
        SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), (location / recycled.filename()).c_str()) == FALSE)
        return reject(L"Recycle escalation fixture unavailable");
    const auto recycleTask = scope.StartDelete({location / recycled.filename()}, true);
    if (! recycleTask.has_value())
        return reject(L"the identity-less Recycle was not admitted");
    const auto escalation = scope.WaitForQuestion(recycleTask.value(), L"identity-less Recycle escalation");
    if (! escalation.has_value() || ! IsByNameEscalation(escalation.value(), false) || escalation->consentNote.find(checkedNote) == std::wstring::npos ||
        escalation->consentNote.find(leftoverNote) != std::wstring::npos ||
        ! scope.Answer(recycleTask.value(), escalation.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the Recycle escalation by name contract does not hold: {}", DescribeIdentityLessPrompt(escalation)));
    const CompletedTaskInfo* recycleEnd = scope.WaitForEnd(recycleTask.value(), L"identity-less Recycle escalation");
    const auto recycleSummary           = FindIdentityLessSummary(operations, recycleTask.value());
    if (recycleEnd == nullptr || recycleEnd->hr != S_OK || std::filesystem::exists(recycled) || ! recycleSummary.has_value() ||
        CountIdentityLessNotes(recycleSummary.value(), L"delete.recycle.byName", IDS_FILEOPS_NOTE_RECYCLE_ESCALATED_BY_NAME) != 1u)
        return reject(std::format(L"the Recycle escalation by name did not remove the item: hr=0x{:08X} exists={} issues=[{}]",
                                  recycleEnd != nullptr ? static_cast<unsigned long>(recycleEnd->hr) : 0ul,
                                  std::filesystem::exists(recycled),
                                  recycleSummary.has_value() ? DescribeIdentityLessIssues(recycleSummary.value()) : std::wstring(L"<no summary>")));

    // 7. Two refused Recycles: one question offers "Delete all remaining by name", which covers both.
    const std::filesystem::path firstRecycled  = root / L"first.bin";
    const std::filesystem::path secondRecycled = root / L"second.bin";
    const std::wstring failList = std::format(L"{}|{}", (location / firstRecycled.filename()).native(), (location / secondRecycled.filename()).native());
    if (! WriteFilledTestFile(firstRecycled, 2048u, 0x55u) || ! WriteFilledTestFile(secondRecycled, 2048u, 0x66u) ||
        SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), failList.c_str()) == FALSE)
        return reject(L"multi-item Recycle escalation fixture unavailable");
    const auto bulkTask = scope.StartDelete({location / firstRecycled.filename(), location / secondRecycled.filename()}, true);
    if (! bulkTask.has_value())
        return reject(L"the identity-less two-item Recycle was not admitted");
    const auto bulkEscalation = scope.WaitForQuestion(bulkTask.value(), L"identity-less two-item escalation");
    if (! bulkEscalation.has_value() || ! IsByNameEscalation(bulkEscalation.value(), true) ||
        ! scope.Answer(bulkTask.value(), bulkEscalation.value(), IdentityLessAction::PermanentDeleteAll))
        return reject(std::format(L"the two-item escalation did not offer Delete all remaining by name: {}", DescribeIdentityLessPrompt(bulkEscalation)));
    const CompletedTaskInfo* bulkEnd = scope.WaitForEnd(bulkTask.value(), L"identity-less two-item escalation");
    const auto bulkSummary           = FindIdentityLessSummary(operations, bulkTask.value());
    // One question for both items: the second escalation used the task-scoped grant.
    const size_t bulkQuestions =
        bulkSummary.has_value()
            ? static_cast<size_t>(std::ranges::count_if(bulkSummary->issueDiagnostics,
                                                        [](const IdentityLessDiagnostic& issue) noexcept { return issue.category == L"item.conflict.prompt"; }))
            : 0u;
    if (bulkEnd == nullptr || bulkEnd->hr != S_OK || bulkQuestions != 1u || std::filesystem::exists(firstRecycled) || std::filesystem::exists(secondRecycled) ||
        ! bulkSummary.has_value() || CountIdentityLessNotes(bulkSummary.value(), L"delete.recycle.byName", IDS_FILEOPS_NOTE_RECYCLE_ESCALATED_BY_NAME) != 2u)
        return reject(
            std::format(L"Delete all remaining by name did not cover both items with one question: hr=0x{:08X} prompts={} first={} second={} issues=[{}]",
                        bulkEnd != nullptr ? static_cast<unsigned long>(bulkEnd->hr) : 0ul,
                        bulkQuestions,
                        std::filesystem::exists(firstRecycled),
                        std::filesystem::exists(secondRecycled),
                        bulkSummary.has_value() ? DescribeIdentityLessIssues(bulkSummary.value()) : std::wstring(L"<no summary>")));

    // 8. A Recycle of a leftover: the guard warns (OK/Cancel, no receipt), the escalation repeats the warning.
    const std::filesystem::path recycledLeftover = root / L"clip.mp4.0123456789abcdef0123456789abcdef_1.rs-tmp";
    if (! WriteFilledTestFile(recycledLeftover, 4096u, 0x77u) ||
        SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), (location / recycledLeftover.filename()).c_str()) == FALSE)
        return reject(L"Recycle leftover fixture unavailable");
    HostResetTestPromptRequestCount();
    const auto leftoverRecycleTask = scope.StartDelete({location / recycledLeftover.filename()}, true, HOST_PROMPT_RESULT_OK);
    HostPromptDebugSnapshot guardPrompt{};
    if (! leftoverRecycleTask.has_value() || HostGetTestPromptRequestCount() != 1u || ! HostGetTestLastPromptDebugSnapshot(guardPrompt) ||
        guardPrompt.presentation != HOST_PROMPT_PRESENTATION_ARTIFACT_TOUCH || guardPrompt.buttons != HOST_PROMPT_BUTTONS_OK_CANCEL)
        return reject(std::format(L"the Recycle of a leftover was not warned about once with OK/Cancel: admitted={} prompts={} presentation={}",
                                  leftoverRecycleTask.has_value(),
                                  HostGetTestPromptRequestCount(),
                                  static_cast<unsigned int>(guardPrompt.presentation)));
    const auto leftoverEscalation = scope.WaitForQuestion(leftoverRecycleTask.value(), L"identity-less leftover escalation");
    if (! leftoverEscalation.has_value() || ! IsByNameEscalation(leftoverEscalation.value(), false) ||
        leftoverEscalation->consentNote.find(leftoverNote) == std::wstring::npos ||
        ! scope.Answer(leftoverRecycleTask.value(), leftoverEscalation.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the leftover escalation did not repeat the leftover warning: {}", DescribeIdentityLessPrompt(leftoverEscalation)));
    const CompletedTaskInfo* leftoverRecycleEnd = scope.WaitForEnd(leftoverRecycleTask.value(), L"identity-less leftover escalation");
    if (leftoverRecycleEnd == nullptr || leftoverRecycleEnd->hr != S_OK || std::filesystem::exists(recycledLeftover))
        return reject(std::format(L"the Recycle leftover was not deleted by name: hr=0x{:08X} exists={}",
                                  leftoverRecycleEnd != nullptr ? static_cast<unsigned long>(leftoverRecycleEnd->hr) : 0ul,
                                  std::filesystem::exists(recycledLeftover)));

    Debug::Perf::Emit(L"FileOps.SelfTest.IdentityLessDeleteByName", viaAlias ? L"loopback-alias" : L"drive-letter", 0u, 8u, viaAlias ? 1u : 0u, S_OK);
    return true;
}

// R7.1 remainder and R7.3: a root the location opened at the pin but another program then holds for
// reading only fails its delete open with a sharing violation reported with both results and Retry,
// never another route; a root the delete bind cannot open (Indeterminate) is never offered by name;
// and a root another live task holds is refused.
[[nodiscard]] bool RunDeleteIdentityLessSharingAndInterlockChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Identity-less sharing and interlock: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-sharing";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");
    const std::wstring sharingText = std::format(L"openHr=0x{:08X}", static_cast<unsigned long>(HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION)));

    // 1. The pin opened the file; a reader without delete sharing arrives while the card waits. The
    //    delete open then fails: both results are reported, the item offers Retry and no other route,
    //    and Retry after the reader left deletes it by name.
    const std::filesystem::path held = root / L"held-after-probe.bin";
    if (! WriteFilledTestFile(held, 4096u, 0x1Bu))
        return reject(L"probe-then-holder fixture unavailable");
    const auto heldTask = scope.StartDelete({location / held.filename()}, false);
    if (! heldTask.has_value())
        return reject(L"the probe-then-holder Delete was not admitted");
    const auto heldCard = scope.WaitForQuestion(heldTask.value(), L"probe-then-holder card");
    if (! heldCard.has_value() || ! IsByNameCard(heldCard.value()))
        return reject(std::format(L"the probe-then-holder Delete did not pin by name: {}", DescribeIdentityLessPrompt(heldCard)));
    wil::unique_hfile reader = HoldForReadingOnly(held);
    if (! reader || ! scope.Answer(heldTask.value(), heldCard.value(), IdentityLessAction::PermanentDelete))
        return reject(L"the reader could not hold the file, or Delete by name was rejected");
    const auto sharing = scope.WaitForQuestion(heldTask.value(), L"probe-then-holder sharing question");
    std::vector<IdentityLessDiagnostic> liveDiagnostics;
    operations->CollectDiagnostics(liveDiagnostics);
    const bool reportedBoth = std::ranges::any_of(liveDiagnostics,
                                                  [&](const IdentityLessDiagnostic& entry) noexcept
    {
        return entry.taskId == heldTask.value() && entry.category == L"delete.permanent.byName" &&
               entry.status == HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION) && entry.message.find(sharingText) != std::wstring::npos &&
               entry.message.find(L"identityHr=") != std::wstring::npos;
    });
    if (! sharing.has_value() || sharing->bucket != IdentityLessBucket::SharingViolation || sharing->status != HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION) ||
        ! PromptHasAction(sharing.value(), IdentityLessAction::Retry) || PromptHasAction(sharing.value(), IdentityLessAction::PermanentDelete) ||
        ! reportedBoth || ! FileSizeEquals(held, 4096u))
        return reject(std::format(L"the sharing failure after the probe was not reported with both results and Retry: reported={} exists={} {}",
                                  reportedBoth,
                                  std::filesystem::exists(held),
                                  DescribeIdentityLessPrompt(sharing)));
    reader.reset();
    if (! scope.Answer(heldTask.value(), sharing.value(), IdentityLessAction::Retry))
        return reject(L"Retry on the sharing question was rejected");
    const CompletedTaskInfo* heldEnd = scope.WaitForEnd(heldTask.value(), L"probe-then-holder Retry");
    if (heldEnd == nullptr || heldEnd->hr != S_OK || std::filesystem::exists(held))
        return reject(std::format(L"Retry after the reader left did not delete by name: hr=0x{:08X} exists={}",
                                  heldEnd != nullptr ? static_cast<unsigned long>(heldEnd->hr) : 0ul,
                                  std::filesystem::exists(held)));

    // 2. A root the delete bind cannot open is Indeterminate: never offered by name, both results logged.
    const std::filesystem::path locked = root / L"locked.bin";
    if (! WriteFilledTestFile(locked, 4096u, 0x2Cu))
        return reject(L"Indeterminate fixture unavailable");
    wil::unique_hfile lockedReader = HoldForReadingOnly(locked);
    if (! lockedReader)
        return reject(L"the reader could not hold the Indeterminate fixture");
    const auto lockedTask = scope.StartDelete({location / locked.filename()}, false);
    if (! lockedTask.has_value())
        return reject(L"the Indeterminate Delete was not admitted");
    const auto lockedQuestion = scope.WaitForQuestion(lockedTask.value(), L"Indeterminate Delete");
    if (lockedQuestion.has_value())
        return reject(std::format(L"an Indeterminate root asked a question: {}", DescribeIdentityLessPrompt(lockedQuestion)));
    const CompletedTaskInfo* lockedEnd = scope.WaitForEnd(lockedTask.value(), L"Indeterminate Delete");
    const auto lockedSummary           = FindIdentityLessSummary(operations, lockedTask.value());
    const bool lockedLogged            = lockedSummary.has_value() && std::ranges::any_of(lockedSummary->issueDiagnostics,
                                                                                          [&](const IdentityLessDiagnostic& issue) noexcept
    {
        return issue.category == L"preparation.deleteRoot" && issue.status == HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION) &&
               issue.message.find(sharingText) != std::wstring::npos && issue.message.find(L"identityHr=not queried") != std::wstring::npos;
    });
    lockedReader.reset();
    if (lockedEnd == nullptr || lockedEnd->hr != HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION) || ! lockedLogged || ! FileSizeEquals(locked, 4096u))
        return reject(std::format(L"an Indeterminate root was not refused with both results: hr=0x{:08X} logged={} exists={} issues=[{}]",
                                  lockedEnd != nullptr ? static_cast<unsigned long>(lockedEnd->hr) : 0ul,
                                  lockedLogged,
                                  std::filesystem::exists(locked),
                                  lockedSummary.has_value() ? DescribeIdentityLessIssues(lockedSummary.value()) : std::wstring(L"<no summary>")));

    // 3. Another live task holds the path (a Recycle waiting on its escalation question): a delete by
    //    name of it is refused at Preparing; the holder's question is then canceled, nothing deleted.
    const std::filesystem::path shared = root / L"shared.bin";
    if (! WriteFilledTestFile(shared, 4096u, 0x3Du) ||
        SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), (location / shared.filename()).c_str()) == FALSE)
        return reject(L"interlock fixture unavailable");
    const auto holderTask = scope.StartDelete({location / shared.filename()}, true);
    if (! holderTask.has_value())
        return reject(L"the holding Recycle was not admitted");
    const auto holderQuestion = scope.WaitForQuestion(holderTask.value(), L"interlock holder question");
    if (! holderQuestion.has_value() || ! IsByNameEscalation(holderQuestion.value(), false))
        return reject(std::format(L"the holding Recycle did not wait on its escalation: {}", DescribeIdentityLessPrompt(holderQuestion)));
    const auto refusedTask = scope.StartDelete({location / shared.filename()}, false);
    if (! refusedTask.has_value())
        return reject(L"the second Delete was not admitted");
    const auto refusedQuestion = scope.WaitForQuestion(refusedTask.value(), L"interlock refused Delete");
    if (refusedQuestion.has_value())
        return reject(std::format(L"a delete by name of a held path asked a question: {}", DescribeIdentityLessPrompt(refusedQuestion)));
    const CompletedTaskInfo* refusedEnd = scope.WaitForEnd(refusedTask.value(), L"interlock refused Delete");
    const auto refusedSummary           = FindIdentityLessSummary(operations, refusedTask.value());
    if (refusedEnd == nullptr || refusedEnd->hr != HRESULT_FROM_WIN32(ERROR_BUSY) || ! refusedSummary.has_value() ||
        CountIdentityLessIssues(refusedSummary.value(), L"delete.byName.heldByAnotherTask", IdentityLessSeverity::Error, HRESULT_FROM_WIN32(ERROR_BUSY)) !=
            1u ||
        ! FileSizeEquals(shared, 4096u))
        return reject(std::format(L"a delete by name of a path another task holds was not refused: hr=0x{:08X} exists={} issues=[{}]",
                                  refusedEnd != nullptr ? static_cast<unsigned long>(refusedEnd->hr) : 0ul,
                                  std::filesystem::exists(shared),
                                  refusedSummary.has_value() ? DescribeIdentityLessIssues(refusedSummary.value()) : std::wstring(L"<no summary>")));
    if (! scope.Answer(holderTask.value(), holderQuestion.value(), IdentityLessAction::Cancel))
        return reject(L"Cancel on the holder's escalation was rejected");
    const CompletedTaskInfo* holderEnd = scope.WaitForEnd(holderTask.value(), L"interlock holder");
    if (holderEnd == nullptr || holderEnd->hr != HRESULT_FROM_WIN32(ERROR_CANCELLED) || ! FileSizeEquals(shared, 4096u))
        return reject(std::format(L"the holder's canceled escalation changed the file: hr=0x{:08X} exists={}",
                                  holderEnd != nullptr ? static_cast<unsigned long>(holderEnd->hr) : 0ul,
                                  std::filesystem::exists(shared)));
    Debug::Perf::Emit(L"FileOps.SelfTest.IdentityLessSharingAndInterlock", L"sharing=retry;indeterminate=refused;held=refused", 0u, 3u, 0u, S_OK);
    return true;
}

// R7.3/R7.6: the touch-guard partition. A Delete item that its location opened but cannot identify
// (any provider without object binding: FTP, SFTP, SCP, S3, MTP, Microsoft Drive; or the Local by-name
// route) is never a receipt item: a permanent Delete's card asks for it and a Recycle is warned about
// without a receipt. Every other touch of such an item, and any item whose open failed, stays refused,
// so registering the provider staging names (R7.6) makes none of their leftovers impossible to delete
// and none of them movable.
[[nodiscard]] bool RunFileOpsIdentityLessGuardPartitionChecks(SelfTestState& /*state*/) noexcept
{
    namespace Artifacts = FileOperationArtifacts;
    const auto reject   = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Identity-less guard partition: {}", reason));
        return false;
    };

    struct ShapeCase final
    {
        std::wstring_view leaf;
        bool possible;
        bool mayHoldOriginal;
    };
    constexpr std::array kShapes{
        ShapeCase{L".rs-bak-0123456789abcdef0123456789abcdef-report.docx", true, true},
        ShapeCase{L".rs-bak-0123456789ABCDEF0123456789ABCDEF", true, true},
        ShapeCase{L".redsalamander-upload-0123456789abcdef0123456789abcdef", true, false},
        ShapeCase{L".redsalamander-writer-0123456789ABCDEF0123456789ABCDEF", true, false},
        ShapeCase{L".redsalamander-rollback-0123456789abcdef0123456789abcdef", true, true},
        ShapeCase{L".report.docx.rs-mtp-overwrite-0123456789abcdef0123456789abcdef.tmp", true, false},
        // I63: the Win32 stages end in a real extension after a 32-hex token (a bridge stage also carries its stream id).
        ShapeCase{L"harbor-timelapse.mp4.60d51a8a47eba25f7f7b699fb5137228_0.rs-tmp", true, false},
        ShapeCase{L"harbor-timelapse.mp4.60D51A8A47EBA25F7F7B699FB5137228_1F.rs-tmp", true, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcdef.rs-tmp", true, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcdef.rs-bak", true, true},
        // Case-only renames on case-insensitive destinations must not bypass the leftover warning/touch guard.
        ShapeCase{L"report.docx.0123456789ABCDEF0123456789ABCDEF.RS-TMP", true, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcdef_1f.Rs-TmP", true, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcdef.RS-BAK", true, true},
        ShapeCase{L".RS-BAK-0123456789abcdef0123456789abcdef-report.docx", true, true},
        ShapeCase{L".REDSALAMANDER-UPLOAD-0123456789abcdef0123456789abcdef", true, false},
        ShapeCase{L".RedSalamander-Writer-0123456789abcdef0123456789abcdef", true, false},
        ShapeCase{L".REDSALAMANDER-ROLLBACK-0123456789abcdef0123456789abcdef", true, true},
        ShapeCase{L".report.docx.RS-MTP-OVERWRITE-0123456789abcdef0123456789abcdef.TMP", true, false},
        // Names written by earlier versions are ordinary files: only the names the current build writes are recognized.
        ShapeCase{L".rs_case_tmp_0123456789abcdef0123456789abcdef", false, false},
        ShapeCase{L".report.docx.rs-mtp-create-0123456789abcdef0123456789abcdef.tmp", false, false},
        ShapeCase{L"movie.mkv.rs_tmp_9D380E53676EAB4315AE57F418F5049D_0", false, false},
        ShapeCase{L"movie.mkv.rs_tmp_0000ABCD_00001234_0000000000ABCDEF_3", false, false},
        ShapeCase{L"report.docx.rs_bak_{01234567-89AB-CDEF-0123-456789ABCDEF}", false, false},
        ShapeCase{L"report.docx.rs_bak_0123456789abcdef0123456789abcdef", false, false},
        ShapeCase{L"report.docx.rs_copy_tmp_0123456789abcdef0123456789abcdef", false, false},
        ShapeCase{L"report.docx.rs_copy_tmp_01234567_89abcdef_0123456789abcdef", false, false},
        ShapeCase{L"report.docx.~rs-write-0123456789abcdef0123456789abcdef.tmp", false, false},
        ShapeCase{L"report.docx.~rs-write-{01234567-89AB-CDEF-0123-456789ABCDEF}.tmp", false, false},
        ShapeCase{L"payload.rs_ren_0123456789abcdef0123456789abcdef", false, false},
        ShapeCase{L"notes.rs_case_tmp_0123456789abcdef0123456789abcdef", false, false},
        ShapeCase{L".report.docx.rs-mtp-create-0123456789abcdef0123456789abcdef.bin", false, false},
        ShapeCase{L"notes.rs_case_tmp_0123", false, false},
        ShapeCase{L"report.docx.rs_bak_0123456789abcdef0123456789abcdeg", false, false},
        ShapeCase{L"report.docx.rs_copy_tmp_0123456789abcdef0123456789abcde", false, false},
        ShapeCase{L".rs_case_tmp_0123456789abcdef0123456789abcdef.txt", false, false},
        ShapeCase{L".rs_case_tmp_0123456789abcdef0123456789abcdeg", false, false},
        ShapeCase{L".rs_case_tmp_0123456789abcdef0123456789abcde", false, false},
        // Near misses stay ordinary.
        ShapeCase{L"report.rs-tmp", false, false},
        ShapeCase{L"report.rs-bak", false, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcde.rs-tmp", false, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcdeg.rs-tmp", false, false},
        ShapeCase{L"report.docx0123456789abcdef0123456789abcdef.rs-tmp", false, false},
        ShapeCase{L".0123456789abcdef0123456789abcdef.rs-tmp", false, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcdef_.rs-tmp", false, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcdef_0.rs-bak", false, false},
        ShapeCase{L"report.docx.0123456789abcdef0123456789abcdef.rs-tmp.txt", false, false},
        ShapeCase{L".rs-bak-0123456789abcdef-report.docx", false, false},
        ShapeCase{L".rs-bak-0123456789abcdef0123456789abcdefreport.docx", false, false},
        ShapeCase{L".redsalamander-upload-0123456789abcdef0123456789abcdeg", false, false},
        ShapeCase{L".redsalamander-upload-0123456789abcdef0123456789abcdef.txt", false, false},
        ShapeCase{L"redsalamander-upload-0123456789abcdef0123456789abcdef", false, false},
        ShapeCase{L".report.docx.rs-mtp-overwrite-0123456789abcdef.tmp", false, false},
        ShapeCase{L".REDSALAMANDER-ROLLBACK-0123456789abcdef0123456789abcdef-1", false, false},
        ShapeCase{L".REDSALAMANDER-UPLOAD-0123456789abcdef0123456789abcdeg", false, false},
        ShapeCase{L".report.RS-MTP-OVERWRITE-0123456789abcdef0123456789abcdef.TMP.txt", false, false},
        ShapeCase{L"report.0123456789abcdef0123456789abcdef.RS-BAK.txt", false, false},
    };
    for (const ShapeCase& shape : kShapes)
    {
        if (Artifacts::HasPossibleArtifactName(shape.leaf) != shape.possible || Artifacts::HasPossibleOriginalArtifactName(shape.leaf) != shape.mayHoldOriginal)
            return reject(std::format(L"name shape '{}' classified possible={} original={}, expected {} {}",
                                      shape.leaf,
                                      Artifacts::HasPossibleArtifactName(shape.leaf),
                                      Artifacts::HasPossibleOriginalArtifactName(shape.leaf),
                                      shape.possible,
                                      shape.mayHoldOriginal));
    }

    const FileSystemPathIdentity slashPaths{
        .pathTextStableIdentity = true,
        .componentComparison    = FileSystemPathComponentComparison::OrdinalCaseSensitive,
        .preferredSeparator     = L'/',
        .acceptedSeparators     = L"/",
        .casePreserving         = true,
        .caseOnlyRename         = FileSystemPathCaseOnlyRename::Supported,
    };
    const FileSystemPathIdentity win32Paths{
        .pathTextStableIdentity = true,
        .componentComparison    = FileSystemPathComponentComparison::OrdinalIgnoreCase,
        .preferredSeparator     = L'\\',
        .acceptedSeparators     = L"\\/",
        .casePreserving         = true,
        .caseOnlyRename         = FileSystemPathCaseOnlyRename::Supported,
    };
    const Artifacts::Endpoint ftp{
        .pluginId = L"builtin/file-system-curl", .instanceId = L"host/default", .profileId = L"curl-ftp", .rootId = L"ftp://127.0.0.1"};
    const Artifacts::Endpoint local{
        .pluginId = L"builtin/file-system", .instanceId = L"host/default", .profileId = L"local-win32-smb", .rootId = L"\\\\nas\\share"};
    // A provider without object binding: BindObjectAuthority reports Unsupported (E_NOINTERFACE).
    const Artifacts::IdentityProbe noBinding{Artifacts::IdentityProbeOutcome::IdentityUnsupported, S_OK, E_NOINTERFACE};
    const Artifacts::IdentityProbe noFileId{Artifacts::IdentityProbeOutcome::IdentityUnsupported, S_OK, HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)};
    const Artifacts::IdentityProbe sharingViolation{Artifacts::IdentityProbeOutcome::OpenFailed, HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION), S_FALSE};
    const auto candidate = [](const Artifacts::Endpoint& endpoint,
                              const FileSystemPathIdentity& paths,
                              std::wstring path,
                              Artifacts::IdentityProbe probe,
                              Artifacts::DeleteHandoff handoff)
    {
        return Artifacts::Candidate{
            .endpoint      = endpoint,
            .pathIdentity  = paths,
            .path          = std::move(path),
            .probeState    = Artifacts::ProbeState::Indeterminate,
            .identityProbe = probe,
            .deleteHandoff = handoff,
        };
    };
    const std::wstring ftpLeftover = L"/pub/.redsalamander-upload-0123456789abcdef0123456789abcdef";

    // 1. A permanent Delete of an FTP leftover: no guard item at all (the provider's card asks).
    const std::array permanentFtp{candidate(ftp, slashPaths, ftpLeftover, noBinding, Artifacts::DeleteHandoff::PermanentCard)};
    Artifacts::TouchGuardRequest request{};
    if (Artifacts::BuildTouchGuardRequest(permanentFtp, request) != S_FALSE || ! request.items.empty() || request.containsPossible)
        return reject(std::format(L"a permanent Delete of an FTP leftover entered the guard ({} items)", request.items.size()));

    // 2. A Recycle-style handoff is warned about and accepted without a receipt.
    const std::array recycleFtp{candidate(ftp, slashPaths, ftpLeftover, noBinding, Artifacts::DeleteHandoff::RecycleWarn)};
    Artifacts::TouchGuardReceipt receipt{};
    if (Artifacts::BuildTouchGuardRequest(recycleFtp, request) != S_OK || request.items.size() != 1u || ! request.items.front().handedOff ||
        request.items.front().revalidatable || ! request.allItemsRevalidatable || Artifacts::AcceptTouchGuard(request, receipt) != S_OK ||
        ! receipt.items.empty())
        return reject(L"a handed-off Recycle item was not warned about without a receipt");

    // 3. Every other touch of the same leftover (a Move, an overwrite) stays refused.
    const std::array moveFtp{candidate(ftp, slashPaths, ftpLeftover, noBinding, Artifacts::DeleteHandoff::None)};
    if (Artifacts::BuildTouchGuardRequest(moveFtp, request) != S_OK || request.items.size() != 1u || request.items.front().handedOff ||
        request.allItemsRevalidatable || Artifacts::AcceptTouchGuard(request, receipt) != HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) || ! receipt.items.empty())
        return reject(L"a Move of an unidentifiable leftover was not refused");

    // 4. An item whose open failed is never handed off, whatever its Delete route.
    const std::array lockedLocal{candidate(
        local, win32Paths, L"\\\\nas\\share\\movie.mkv.9d380e53676eab4315ae57f418f5049d_0.rs-tmp", sharingViolation, Artifacts::DeleteHandoff::PermanentCard)};
    if (Artifacts::BuildTouchGuardRequest(lockedLocal, request) != S_OK || request.items.size() != 1u || request.items.front().handedOff ||
        Artifacts::AcceptTouchGuard(request, receipt) != HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED))
        return reject(L"an item whose open failed was handed to a by-name route");

    // 5. Mixed: a bound leftover keeps its receipt and the worker revalidates only that item; an item
    //    handed off is filtered, a handed-off item that turned bindable is a mismatch.
    Artifacts::Candidate bound = candidate(local,
                                           win32Paths,
                                           L"\\\\nas\\share\\clip.mp4.0123456789abcdef0123456789abcdef_1.rs-tmp",
                                           Artifacts::IdentityProbe{Artifacts::IdentityProbeOutcome::Bound, S_OK, S_OK},
                                           Artifacts::DeleteHandoff::None);
    bound.probeState           = Artifacts::ProbeState::Present;
    bound.currentIdentity      = Artifacts::Identity{
        .objectId      = {std::byte{0x01}, std::byte{0x02}, std::byte{0x03}, std::byte{0x04}},
        .revisionId    = {std::byte{0x10}},
        .pathProfileId = L"local-win32-smb",
        .kind          = FILESYSTEM_BOUND_REGULAR_FILE,
    };
    const Artifacts::Candidate handedOff =
        candidate(local, win32Paths, L"\\\\nas\\share\\movie.mkv.9d380e53676eab4315ae57f418f5049d_0.rs-tmp", noFileId, Artifacts::DeleteHandoff::RecycleWarn);
    const std::array mixed{bound, handedOff};
    if (Artifacts::BuildTouchGuardRequest(mixed, request) != S_OK || request.items.size() != 2u || ! request.allItemsRevalidatable ||
        Artifacts::AcceptTouchGuard(request, receipt) != S_OK || receipt.items.size() != 1u || Artifacts::RevalidateTouchGuard(receipt, mixed) != S_OK)
        return reject(L"a mixed request did not keep the bound item's receipt and revalidate it alone");
    Artifacts::Candidate replaced          = bound;
    replaced.currentIdentity.revisionId[0] = std::byte{0x11};
    const std::array replacedMix{replaced, handedOff};
    if (Artifacts::RevalidateTouchGuard(receipt, replacedMix) != HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH))
        return reject(L"a replaced receipt item revalidated");
    Artifacts::Candidate nowBindable     = handedOff;
    nowBindable.identityProbe            = Artifacts::IdentityProbe{Artifacts::IdentityProbeOutcome::Bound, S_OK, S_OK};
    nowBindable.probeState               = Artifacts::ProbeState::Present;
    nowBindable.currentIdentity          = bound.currentIdentity;
    nowBindable.currentIdentity.objectId = {std::byte{0x09}};
    const std::array turnedBindable{bound, nowBindable};
    if (Artifacts::RevalidateTouchGuard(receipt, turnedBindable) != HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH))
        return reject(L"an item handed off at admission that became bindable was not a mismatch");

    // 6. A forged request cannot smuggle an identity-less item into a receipt.
    Artifacts::TouchGuardRequest forged{};
    forged.containsPossible      = true;
    forged.allItemsRevalidatable = true;
    forged.items.push_back(Artifacts::TouchGuardItem{.classification = Artifacts::Classification::Possible,
                                                     .endpoint       = ftp,
                                                     .pathIdentity   = slashPaths,
                                                     .path           = ftpLeftover,
                                                     .identityProbe  = noBinding,
                                                     .revalidatable  = true,
                                                     .handedOff      = true});
    if (Artifacts::AcceptTouchGuard(forged, receipt) != HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED))
        return reject(L"a handed-off item claiming an identity was accepted");
    forged.items.front().revalidatable = false;
    forged.items.front().identityProbe = sharingViolation;
    if (Artifacts::AcceptTouchGuard(forged, receipt) != HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED))
        return reject(L"a handed-off item whose open failed was accepted");

    Debug::Perf::Emit(
        L"FileOps.SelfTest.IdentityLessGuardPartition", L"shapes;permanent=card;recycle=warn;move=refused;openFailed=refused", 0u, kShapes.size(), 6u, S_OK);
    return true;
}

// I35 R7.5: the leftover listing's subfolder walk, run on the test thread: it lists the Possible names
// below the folder, never enters a link or a leftover folder, reports its folder, item and depth bounds
// each by its own flag, and ends at once when stopped.
[[nodiscard]] bool RunFileOpsLeftoverCleanupWalkBoundsChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Leftover cleanup walk bounds: {}", reason));
        return false;
    };
    if (! state.fsLocal)
        return reject(L"Local provider unavailable");
    const std::filesystem::path root    = state.tempRoot / L"leftover-walk";
    const std::filesystem::path outside = state.tempRoot / L"leftover-walk-outside";
    if (! RecreateEmptyDirectory(root / L"sub" / L"deeper") || ! RecreateEmptyDirectory(outside))
        return reject(L"case root unavailable");
    const auto removeRoots                  = wil::scope_exit([&]() noexcept
    {
        static_cast<void>(SelfTest::RemoveAll(root));
        static_cast<void>(SelfTest::RemoveAll(outside));
    });
    const std::wstring tail                 = L".00112233445566778899aabbccddeeff_0.rs-tmp";
    const std::filesystem::path top         = root / (L"a.mkv" + tail);
    const std::filesystem::path middle      = root / L"sub" / (L"b.bin" + tail);
    const std::filesystem::path deep        = root / L"sub" / L"deeper" / (L"c.bin" + tail);
    const std::filesystem::path leftoverDir = root / L"folder.00112233445566778899aabbccddeeff_1.rs-tmp";
    const std::filesystem::path inner       = leftoverDir / (L"inner.bin" + tail);
    const std::filesystem::path beyondLink  = outside / (L"e.bin" + tail);
    if (! WriteFilledTestFile(top, 512u, 0x71u) || ! WriteFilledTestFile(middle, 512u, 0x72u) || ! WriteFilledTestFile(deep, 512u, 0x73u) ||
        ! RecreateEmptyDirectory(leftoverDir) || ! WriteFilledTestFile(inner, 512u, 0x74u) || ! WriteFilledTestFile(beyondLink, 512u, 0x75u) ||
        ! TryCreateJunction(root / L"link", outside))
        return reject(L"fixtures (including the junction) unavailable");

    const auto scan = [&](size_t maxFolders,
                          size_t maxRows,
                          size_t maxDepth,
                          bool cancel,
                          FolderWindow::LeftoverScanDebugResult& result,
                          const std::filesystem::path& failReadDirectory = {}) noexcept
    { return FolderWindow::DebugScanLeftoversForSelfTest(state.fsLocal.get(), root, maxFolders, maxRows, maxDepth, cancel, result, failReadDirectory); };
    const auto listed = [](const FolderWindow::LeftoverScanDebugResult& result, const std::filesystem::path& path) noexcept
    { return std::ranges::find(result.rows, path) != result.rows.end(); };
    const auto describe = [](const FolderWindow::LeftoverScanDebugResult& result)
    {
        std::wstring text = std::format(L"folderLimit={} rowLimit={} depthLimit={} canceled={} incompleteFolders={} invalidNames={} firstError=0x{:08X} rows=[",
                                        result.folderLimit,
                                        result.rowLimit,
                                        result.depthLimit,
                                        result.canceled,
                                        result.incompleteFolderCount,
                                        result.invalidChildNameCount,
                                        static_cast<unsigned long>(result.firstError));
        for (const std::filesystem::path& row : result.rows)
            text += row.filename().native() + L";";
        return text + L"]";
    };

    // 1. Unbounded: the three leftovers and the leftover folder (listed, not entered); nothing beyond the link.
    FolderWindow::LeftoverScanDebugResult full{};
    if (FAILED(scan(4096u, 4096u, 32u, false, full)) || full.rows.size() != 4u || ! listed(full, top) || ! listed(full, middle) || ! listed(full, deep) ||
        ! listed(full, leftoverDir) || listed(full, inner) ||
        std::ranges::any_of(full.rows, [&](const std::filesystem::path& row) noexcept { return row.filename() == beyondLink.filename(); }) ||
        full.folderLimit || full.rowLimit || full.depthLimit || full.canceled || full.incompleteFolderCount != 0u || full.invalidChildNameCount != 0u)
        return reject(std::format(L"the unbounded walk listed the wrong rows: {}", describe(full)));

    // 2. Depth: two levels reach `sub` but not `deeper`, and say so.
    FolderWindow::LeftoverScanDebugResult shallow{};
    if (FAILED(scan(4096u, 4096u, 2u, false, shallow)) || shallow.rows.size() != 3u || listed(shallow, deep) || ! listed(shallow, middle) ||
        ! shallow.depthLimit || shallow.folderLimit || shallow.rowLimit)
        return reject(std::format(L"the depth bound was not reported: {}", describe(shallow)));

    // 3. Folders: one folder read, the rest reported as not searched.
    FolderWindow::LeftoverScanDebugResult oneFolder{};
    if (FAILED(scan(1u, 4096u, 32u, false, oneFolder)) || oneFolder.rows.size() != 2u || ! listed(oneFolder, top) || ! listed(oneFolder, leftoverDir) ||
        ! oneFolder.folderLimit || oneFolder.rowLimit || oneFolder.depthLimit)
        return reject(std::format(L"the folder bound was not reported: {}", describe(oneFolder)));

    // 4. Items: the first one listed, the item bound reported (not the folder bound).
    FolderWindow::LeftoverScanDebugResult oneRow{};
    if (FAILED(scan(4096u, 1u, 32u, false, oneRow)) || oneRow.rows.size() != 1u || ! oneRow.rowLimit || oneRow.folderLimit)
        return reject(std::format(L"the item bound was not reported: {}", describe(oneRow)));

    // 5. Stopped before the first folder: nothing listed, canceled.
    FolderWindow::LeftoverScanDebugResult stopped{};
    if (FAILED(scan(4096u, 4096u, 32u, true, stopped)) || ! stopped.rows.empty() || ! stopped.canceled)
        return reject(std::format(L"a stopped walk did not end at once: {}", describe(stopped)));

    // 6. An unreadable child keeps rows already found and rows from independent branches, then reports
    // one incomplete folder with the provider failure HRESULT. This makes a partial result visible
    // without claiming that the traversal completed.
    FolderWindow::LeftoverScanDebugResult partial{};
    if (FAILED(scan(4096u, 4096u, 32u, false, partial, root / L"sub")) || partial.incompleteFolderCount != 1u ||
        partial.firstError != HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED) || ! listed(partial, top) || ! listed(partial, leftoverDir) || listed(partial, middle) ||
        listed(partial, deep) || listed(partial, inner))
        return reject(std::format(L"the incomplete walk did not preserve the validated partial result: {}", describe(partial)));

    FolderWindow::LeftoverScanDebugResult missing{};
    if (FAILED(FolderWindow::DebugScanLeftoversForSelfTest(state.fsLocal.get(), root / L"missing", 4096u, 4096u, 32u, false, missing)) ||
        missing.incompleteFolderCount != 1u || SUCCEEDED(missing.firstError) || ! missing.rows.empty())
        return reject(std::format(L"a failed root scan was not reported as incomplete: {}", describe(missing)));

    Debug::Perf::Emit(L"FileOps.SelfTest.LeftoverCleanupWalkBounds", L"full;depth;folders;items;stop;partial;rootFailure", 0u, 7u, 0u, S_OK);
    return true;
}

// Final retirement must return promptly while an untrusted provider is still inside its synchronous
// directory read. Releasing the provider afterwards must retire exactly the worker-held COM reference
// and must not deliver a completion to the message-only probe window.
[[nodiscard]] bool RunFileOpsLeftoverScanWorkerRetirementChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Leftover scan worker retirement: {}", reason));
        return false;
    };
    wil::unique_handle entered(CreateEventW(nullptr, TRUE, FALSE, nullptr));
    wil::unique_handle reaped(CreateEventW(nullptr, TRUE, FALSE, nullptr));
    if (! entered || ! reaped)
    {
        return reject(L"held-read/reaped events could not be created");
    }

    LeftoverScanCompletionProbe probe;
    wil::unique_hwnd probeWindow(CreateLeftoverScanCompletionProbeWindow(probe));
    if (! probeWindow)
    {
        return reject(L"message-only completion probe window could not be created");
    }

    auto providerOwner = std::make_unique<UncontainedNeverReturningFileSystem>("{}", true, true, true);
    if (! providerOwner->BlockedReadReady())
    {
        return reject(L"provider held-read pipe could not be created");
    }
    UncontainedNeverReturningFileSystem* const provider = providerOwner.get();
    provider->SetBlockReadDirectoryInfoForSelfTest(entered.get());
    wil::com_ptr<IFileSystem> providerReference;
    providerReference.attach(static_cast<IFileSystem*>(providerOwner.release()));

    auto unblockProvider = wil::scope_exit([&]() noexcept
    {
        provider->ReleaseBlockedRead();
        if (WaitForSingleObject(reaped.get(), 5000u) != WAIT_OBJECT_0)
        {
            Debug::Error(L"Leftover scan test worker did not reap after the provider gate was released.");
        }
    });

    DWORD retirementElapsedMs = MAXDWORD;
    const HRESULT retireHr    = FolderWindow::DebugRetireLeftoverScanWorkerForSelfTest(
        providerReference.get(), state.tempRoot / L"leftover-held-provider", probeWindow.get(), entered.get(), reaped.get(), retirementElapsedMs);
    if (FAILED(retireHr))
    {
        return reject(std::format(L"worker could not reach its held provider read (hr=0x{:08X})", static_cast<unsigned long>(retireHr)));
    }
    if (retirementElapsedMs > 200u || provider->ProviderOperationCallCount() != 1u || provider->ReferenceCountForSelfTest() != 2u)
    {
        return reject(std::format(L"final retirement blocked or dropped provider ownership (elapsedMs={}, calls={}, refs={})",
                                  retirementElapsedMs,
                                  provider->ProviderOperationCallCount(),
                                  provider->ReferenceCountForSelfTest()));
    }

    provider->ReleaseBlockedRead();
    static_cast<void>(unblockProvider.release());
    const auto retired = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept { return WaitForSingleObject(reaped.get(), 0u) == WAIT_OBJECT_0; },
                                                                       {.timeout = std::chrono::seconds{5}, .operationName = L"leftover scan worker reaper"});
    MSG message{};
    while (PeekMessageW(&message, probeWindow.get(), WndMsg::kLeftoverCleanupScanComplete, WndMsg::kLeftoverCleanupScanComplete, PM_REMOVE))
    {
        TranslateMessage(&message);
        DispatchMessageW(&message);
    }
    if (! retired.conditionMet || ! provider->WaitForBlockedReadReturn(1000u) || provider->ReferenceCountForSelfTest() != 1u ||
        probe.delivered.load(std::memory_order_acquire) != 0u)
    {
        return reject(std::format(L"provider/context did not retire cleanly or a late completion was delivered (reaped={}, refs={}, messages={})",
                                  retired.conditionMet ? 1u : 0u,
                                  provider->ReferenceCountForSelfTest(),
                                  probe.delivered.load(std::memory_order_acquire)));
    }

    Debug::Perf::Emit(L"FileOps.SelfTest.LeftoverScanWorkerRetirement", L"held-provider;bounded-final-stop;context-release;no-late-post", 0u, 1u, 0u, S_OK);
    return true;
}

// R7.4 (plan 7.3): a bridge Copy to the loopback alias whose owned-stage removal takes one second (a
// cancelable synchronous read stands in for a slow SMB disposition) under a requested cancel. The
// cancel watch must leave that cleanup alone for its budget: the stage is removed, its disposition is
// Removed and no bridge.stage.abort* diagnostic is recorded.
[[nodiscard]] bool RunFileOpsOwnedStageCleanupBudgetChecks(SelfTestState& state, std::wstring& skipped) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Owned-stage cleanup budget: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");
    if (uncStatus == LoopbackShareStatus::Unreachable)
    {
        skipped = L"The loopback administrative share is not reachable.";
        AppendLog(L"Owned-stage cleanup budget: the loopback administrative share is not reachable; environment-gated case skipped.");
        return true;
    }
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path root = state.tempRoot / L"owned-stage-cleanup-budget";
    if (! RecreateEmptyDirectory(root / L"src") || ! RecreateEmptyDirectory(root / L"dst"))
        return reject(L"case root unavailable");
    const auto removeRoot                   = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path source      = root / L"src" / L"payload.bin";
    const std::filesystem::path destination = LoopbackShareAlias(root / L"dst");
    if (! WriteFilledTestFile(source, 8u * 1024u * 1024u, 0x3Cu))
        return reject(L"source fixture unavailable");
    IdentityLessCaseScope scope(state, operations);
    // Verify after copy routes a Local Copy through the host bridge and its owned stage.
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = true;
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessStageDelayFire.data(), nullptr));
    if (SetEnvironmentVariableW(kIdentityLessStageDelayRoot.data(), destination.c_str()) == FALSE)
        return reject(L"the stage-cleanup delay could not be armed");

    const auto copyTask = StartFileOperationAndGetId(operations,
                                                     FILESYSTEM_COPY,
                                                     FolderWindow::Pane::Left,
                                                     FolderWindow::Pane::Right,
                                                     state.fsLocal,
                                                     {source},
                                                     destination,
                                                     FILESYSTEM_FLAG_NONE,
                                                     false,
                                                     512u * 1024u,
                                                     FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                     false,
                                                     state.fsLocal);
    if (! copyTask.has_value())
        return reject(L"the bridge Copy was not admitted");
    scope.Track(copyTask.value());
    const auto staged            = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return HasStageLeafIn(root / L"dst") || state.completedTasks.contains(copyTask.value());
    }, {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"bridge owned stage"});
    IdentityLessTask* const task = operations->FindTask(copyTask.value());
    // The host bridge names its owned stage (`<leaf>.<32 hex>_<stream>.rs-tmp`): seeing one proves the route under test.
    if (! staged.conditionMet || state.completedTasks.contains(copyTask.value()) || task == nullptr)
        return reject(L"the bridge Copy never showed its owned stage while running");
    task->RequestCancel();
    const CompletedTaskInfo* ended = scope.WaitForEnd(copyTask.value(), L"canceled bridge Copy");
    const auto summary             = FindIdentityLessSummary(operations, copyTask.value());
    const std::wstring fired       = GetEnvVarTrimmed(kIdentityLessStageDelayFire);
    const bool abortRecorded       = summary.has_value() && std::ranges::any_of(summary->issueDiagnostics, [](const IdentityLessDiagnostic& issue) noexcept {
        return issue.category.starts_with(L"bridge.stage.abort");
    });
    const auto* item               = ended != nullptr && ended->sourceItemResults.size() == 1u && ended->sourceItemResults.front().has_value()
                                         ? &ended->sourceItemResults.front().value()
                                         : nullptr;
    if (ended == nullptr || ended->hr != HRESULT_FROM_WIN32(ERROR_CANCELLED) || item == nullptr ||
        item->ownedStageDisposition != FileOperations::OwnedStageDisposition::Removed || fired != L"1" || abortRecorded || HasStageLeafIn(root / L"dst") ||
        ! summary.has_value() || summary->retainedOwnedStageCount != 0u || summary->unknownOwnedStageCount != 0u)
        return reject(std::format(L"the delayed stage cleanup did not survive the cancel watch: hr=0x{:08X} stage={} fired='{}' abortRecorded={} "
                                  L"leftover={} issues=[{}]",
                                  ended != nullptr ? static_cast<unsigned long>(ended->hr) : 0ul,
                                  item != nullptr ? static_cast<unsigned int>(item->ownedStageDisposition) : 255u,
                                  fired,
                                  abortRecorded,
                                  HasStageLeafIn(root / L"dst"),
                                  summary.has_value() ? DescribeIdentityLessIssues(summary.value()) : std::wstring(L"<no summary>")));
    Debug::Perf::Emit(L"FileOps.SelfTest.OwnedStageCleanupBudget", L"delay=1000ms;budget=2000ms;stage=Removed", 0u, 1u, 0u, S_OK);
    return true;
}

// Plan 7.3 `Delete_NasFileIdInfoUnsupportedByName` on the registered share (path.smb.primary): the
// location exposes no FileIdInfo, so BindObject is Unsupported and the corroboration facts carry the
// 64-bit file index the share reports (with its volume serial, corroboration only; the plan expected
// a zero serial, the share reports one through GetFileInformationByHandle, so the serial is logged and
// not asserted); the file is deleted by name behind its consent. Only a unique per-run child is
// written; R7.7: the share's @Recycle may keep what is deleted, so only the visible tree is asserted.
[[nodiscard]] bool RunDeleteNasFileIdInfoUnsupportedByNameChecks(SelfTestState& state, std::wstring& skipped) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"NAS delete by name: {}", reason));
        return false;
    };
    const auto smbRoot = ResolveSmbSelfTestRootForSelfTest(skipped);
    if (! smbRoot.has_value())
    {
        AppendLog(std::format(L"NAS delete by name unavailable: {}.", skipped));
        return true;
    }
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path child = std::filesystem::path(smbRoot.value()) /
                                        std::format(L"identity-less-{}-{:X}", GetCurrentProcessId(), static_cast<unsigned long long>(GetTickCount64()));
    if (CreateDirectoryW(child.c_str(), nullptr) == FALSE)
        return reject(L"could not create the exclusive SMB fixture child");
    const auto removeChild = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(child)); });
    IdentityLessCaseScope scope(state, operations);
    const std::filesystem::path victim = child / L"nas-by-name.bin";
    if (! WriteFilledTestFile(victim, 64u * 1024u, 0x6Du))
        return reject(L"NAS fixture unavailable");

    wil::com_ptr<IFileSystemObjectBinding> binding;
    wil::com_ptr<IFileSystemIdentityDelete> identityDelete;
    if (FAILED(state.fsLocal->QueryInterface(__uuidof(IFileSystemObjectBinding), binding.put_void())) || ! binding ||
        FAILED(state.fsLocal->QueryInterface(__uuidof(IFileSystemIdentityDelete), identityDelete.put_void())) || ! identityDelete)
        return reject(L"the Local provider lacks object binding or its delete by name");
    wil::com_ptr<IFileSystemBoundObject> boundObject;
    const HRESULT bindHr =
        binding->BindObject(victim.c_str(), static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA), boundObject.put());
    FileSystemDeleteIdentity corroboration{};
    corroboration.sizeBytes = sizeof(corroboration);
    const HRESULT resolveHr = identityDelete->ResolveDeleteIdentity(victim.c_str(), nullptr, &corroboration);
    const std::wstring_view facts(corroboration.identity, ::wcsnlen(corroboration.identity, std::size(corroboration.identity)));
    if (bindHr != HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) || boundObject || resolveHr != S_OK || facts.find(L"|i=") == std::wstring_view::npos ||
        facts.find(L"|v=") == std::wstring_view::npos)
        return reject(std::format(L"the share did not behave as the probed NAS: bind=0x{:08X} resolve=0x{:08X} facts='{}'",
                                  static_cast<unsigned long>(bindHr),
                                  static_cast<unsigned long>(resolveHr),
                                  facts));

    const auto fileStarted = std::chrono::steady_clock::now();
    const auto deleteTask  = scope.StartDelete({victim}, false);
    if (! deleteTask.has_value())
        return reject(L"the NAS Delete was not admitted");
    const auto card                = scope.WaitForQuestion(deleteTask.value(), L"NAS by-name card");
    const uint64_t fileAdmissionUs = Debug::Perf::ElapsedUs(fileStarted);
    const auto fileAsked           = std::chrono::steady_clock::now();
    if (! card.has_value() || ! IsByNameCard(card.value()) || ! scope.Answer(deleteTask.value(), card.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the NAS Delete did not ask its by-name consent: {}", DescribeIdentityLessPrompt(card)));
    const CompletedTaskInfo* ended = scope.WaitForEnd(deleteTask.value(), L"NAS Delete by name");
    const auto summary             = FindIdentityLessSummary(operations, deleteTask.value());
    if (ended == nullptr || ended->hr != S_OK || std::filesystem::exists(victim) || ! summary.has_value() ||
        CountIdentityLessIssues(summary.value(), L"delete.permanent.byName", IdentityLessSeverity::Info, S_OK) != 1u)
        return reject(std::format(L"the NAS file was not deleted by name: hr=0x{:08X} visible={} issues=[{}]",
                                  ended != nullptr ? static_cast<unsigned long>(ended->hr) : 0ul,
                                  std::filesystem::exists(victim),
                                  summary.has_value() ? DescribeIdentityLessIssues(summary.value()) : std::wstring(L"<no summary>")));
    Debug::Perf::EmitDurationUs(L"FileOps.SelfTest.NasDeleteConsent", L"regular-file", Debug::Perf::ElapsedUs(fileAsked), fileAdmissionUs, 1u, ended->hr);

    // Recycle refusal on a legacy temporary filename must offer corroborated deletion and use
    // the same metadata access as the deleting handle before the user answers.
    {
        const auto recycled = child / L"stale.bin.rs_tmp_0123456789ABCDEF0123456789ABCDEF_0";
        if (! WriteFilledTestFile(recycled, 4096u, 0x44u))
            return reject(L"SMB Recycle escalation fixture unavailable");
        constexpr std::wstring_view observedEnv = L"REDSALAMANDER_FILEOPS_SMB_DELETE_CORROBORATION_OBSERVED";
        const RedSalamander::TestSupport::ScopedEnvironmentVariable observed(observedEnv, std::nullopt);
        const RedSalamander::TestSupport::ScopedEnvironmentVariable probe(L"REDSALAMANDER_FILEOPS_SMB_DELETE_CORROBORATION_PROBE", recycled.native());
        const RedSalamander::TestSupport::ScopedEnvironmentVariable refusal(kIdentityLessRecycleFailEnv, recycled.native());
        const auto task = scope.StartDelete({recycled}, true);
        if (! task.has_value())
            return reject(L"the SMB Recycle was not admitted");
        const auto question = scope.WaitForQuestion(task.value(), L"SMB Recycle escalation");
        std::error_code error;
        if (! question.has_value() || ! IsByNameEscalation(question.value(), false) || ! std::filesystem::is_regular_file(recycled, error) || error ||
            GetEnvironmentVariableW(observedEnv.data(), nullptr, 0u) == 0u ||
            ! scope.Answer(task.value(), question.value(), IdentityLessAction::PermanentDelete))
            return reject(std::format(L"the SMB Recycle did not offer deletion with delete-access corroboration: {}", DescribeIdentityLessPrompt(question)));
        const auto* completion = scope.WaitForEnd(task.value(), L"SMB Recycle permanent fallback");
        const auto result      = FindIdentityLessSummary(operations, task.value());
        const bool stillExists = std::filesystem::exists(recycled, error);
        if (completion == nullptr || completion->hr != S_OK || stillExists || error || ! result.has_value() ||
            CountIdentityLessNotes(result.value(), L"delete.recycle.byName", IDS_FILEOPS_NOTE_RECYCLE_ESCALATED_BY_NAME) != 1u)
            return reject(std::format(L"the SMB Recycle permanent fallback did not remove the file: issues=[{}]",
                                      result.has_value() ? DescribeIdentityLessIssues(result.value()) : std::wstring(L"<no summary>")));
        AppendLog(L"NAS delete by name: confirmed Recycle fallback used delete-access corroboration and removed the file.");
    }

    // A small folder on the share pins its whole listing (digest and counts: two files,
    // one folder, no link); its entries are then compared, one by one, on the share's own handles and the
    // folder is deleted by name.
    const std::filesystem::path tree = child / L"nas-by-name-tree";
    if (! RecreateEmptyDirectory(tree / L"sub") || ! WriteFilledTestFile(tree / L"a.bin", 8u * 1024u, 0x6Eu) ||
        ! WriteFilledTestFile(tree / L"sub" / L"b.bin", 4u * 1024u, 0x6Fu))
        return reject(L"NAS folder fixture unavailable");
    FileSystemDeleteIdentity treeFacts{};
    treeFacts.sizeBytes         = sizeof(treeFacts);
    const HRESULT treeResolveHr = identityDelete->ResolveDeleteIdentity(tree.c_str(), nullptr, &treeFacts);
    const std::wstring treeText(treeFacts.identity, ::wcsnlen(treeFacts.identity, std::size(treeFacts.identity)));
    if (treeResolveHr != S_OK || treeFacts.isDirectory == FALSE || treeText.find(L"|m=") == std::wstring::npos ||
        treeText.find(L"|n=2.1.0") == std::wstring::npos)
        return reject(std::format(L"the NAS folder did not pin its listing: resolve=0x{:08X} facts='{}'", static_cast<unsigned long>(treeResolveHr), treeText));
    const auto treeStarted = std::chrono::steady_clock::now();
    const auto treeTask    = scope.StartDelete({tree}, false);
    if (! treeTask.has_value())
        return reject(L"the NAS folder Delete was not admitted");
    const auto treeCard            = scope.WaitForQuestion(treeTask.value(), L"NAS folder by-name card");
    const uint64_t treeAdmissionUs = Debug::Perf::ElapsedUs(treeStarted);
    const auto treeAsked           = std::chrono::steady_clock::now();
    if (! treeCard.has_value() || ! IsByNameCard(treeCard.value()) || ! scope.Answer(treeTask.value(), treeCard.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the NAS folder Delete did not ask its by-name consent: {}", DescribeIdentityLessPrompt(treeCard)));
    const CompletedTaskInfo* treeEnded = scope.CancelQuestionsUntilEnd(treeTask.value(), L"NAS folder Delete by name");
    const auto treeSummary             = FindIdentityLessSummary(operations, treeTask.value());
    if (treeEnded == nullptr || treeEnded->hr != S_OK || std::filesystem::exists(tree))
        return reject(std::format(L"the NAS folder was not deleted by name: hr=0x{:08X} visible={} issues=[{}]",
                                  treeEnded != nullptr ? static_cast<unsigned long>(treeEnded->hr) : 0ul,
                                  std::filesystem::exists(tree),
                                  treeSummary.has_value() ? DescribeIdentityLessIssues(treeSummary.value()) : std::wstring(L"<no summary>")));
    Debug::Perf::EmitDurationUs(L"FileOps.SelfTest.NasDeleteConsent", L"pinned-tree", Debug::Perf::ElapsedUs(treeAsked), treeAdmissionUs, 4u, treeEnded->hr);

    // Pause a local-to-SMB Copy at publication. Delete its unrelated siblings
    // during the Copy, then change the held output before Delete can recheck it.
    const auto copyInput     = state.tempRoot / (child.filename().native() + L"-publisher.bin");
    const auto output        = child / copyInput.filename();
    const auto unrelated     = child / L"unrelated.bin";
    const auto oldStage      = child / L"unrelated.bin.rs_tmp_00000000000000000000000000000001_0";
    const auto unrelatedTree = child / L"unrelated-folder";
    const std::string payload(32u * 1024u, 'S');
    std::error_code treeError;
    if (! WriteFilledTestFile(copyInput, payload.size(), 0x53u) || ! WriteFilledTestFile(unrelated, 123u, 0x54u) ||
        ! WriteFilledTestFile(oldStage, 81u, 0x56u) || ! std::filesystem::create_directory(unrelatedTree, treeError) ||
        ! WriteFilledTestFile(unrelatedTree / L"child.bin", 79u, 0x55u))
        return reject(L"the SMB overlap fixture could not be seeded");
    SetFileOpsLiveOutputPublishedPauseForSelfTest(true);
    const auto copy = StartFileOperationAndGetId(
        operations, FILESYSTEM_COPY, FolderWindow::Pane::Left, FolderWindow::Pane::Right, state.fsLocal, {copyInput}, child, FILESYSTEM_FLAG_NONE, false);
    if (! copy)
        return reject(L"the concurrent SMB Copy was not admitted");
    scope.Track(copy.value());
    const auto atPublication = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return HasFileOpsLiveOutputPublishedPauseEnteredForSelfTest() || state.completedTasks.contains(copy.value());
    }, {.timeout = SelfTest::Scale(std::chrono::seconds(10)), .operationName = L"SMB Copy publication gate"});
    if (! atPublication.conditionMet || ! HasFileOpsLiveOutputPublishedPauseEnteredForSelfTest() || ! FileSizeEquals(output, payload.size()))
        return reject(L"the SMB Copy did not hold its published output");

    const auto mixed = scope.StartDelete({output, unrelated, oldStage, unrelatedTree}, false);
    if (! mixed)
        return reject(L"the mixed SMB Delete was not admitted");
    const auto mixedCard = scope.WaitForQuestion(mixed.value(), L"mixed SMB Delete by-name card");
    if (! mixedCard || ! IsByNameCard(mixedCard.value()) || ! scope.Answer(mixed.value(), mixedCard.value(), IdentityLessAction::PermanentDelete))
        return reject(L"the mixed SMB Delete did not ask about its selection");
    const auto pathIsGone = [](const std::filesystem::path& path) noexcept
    {
        std::error_code error;
        return ! std::filesystem::exists(path, error) && ! error;
    };
    const auto unrelatedGone = [&]() noexcept { return pathIsGone(unrelated) && pathIsGone(oldStage) && pathIsGone(unrelatedTree); };
    const auto alongside     = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return unrelatedGone() || ! HasFileOpsLiveOutputPublishedPauseEnteredForSelfTest();
    }, {.timeout = std::chrono::seconds(7), .operationName = L"unrelated SMB deletes while Copy is active"});
    if (! alongside.conditionMet || ! HasFileOpsLiveOutputPublishedPauseEnteredForSelfTest() || ! unrelatedGone() || ! FileSizeEquals(output, payload.size()))
        return reject(L"the unrelated SMB Delete items did not finish beside the Copy, or the Copy output was removed too soon");
    SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(true);
    ReleaseFileOpsLiveOutputPublishedPauseForSelfTest();
    const auto* copyEnd        = scope.WaitForEnd(copy.value(), L"SMB Copy after publication");
    const bool copySucceeded   = copyEnd != nullptr && copyEnd->hr == S_OK;
    const auto waitingToDelete = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest() || state.completedTasks.contains(mixed.value());
    }, {.timeout = std::chrono::seconds(7), .operationName = L"overlapping SMB Delete after the Copy claim ends"});
    const bool outputChanged   = copySucceeded && waitingToDelete.conditionMet && HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest() &&
                                 ShiftIdentityLessLastWrite(output);
    ReleaseFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest();
    if (! outputChanged)
        return reject(L"the fixture could not change the output after the Copy and before Delete rechecked it");
    constexpr HRESULT outputMismatch = HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    const auto refusal               = scope.WaitForQuestion(mixed.value(), L"changed SMB output refusal");
    if (! refusal || refusal->status != outputMismatch || ! scope.Answer(mixed.value(), refusal.value(), IdentityLessAction::Skip))
        return reject(L"the overlapping SMB Delete did not refuse the changed output");
    const auto* mixedEnd = scope.WaitForEnd(mixed.value(), L"overlapping SMB Delete after Copy");
    if (! mixedEnd || ! unrelatedGone() || ! SelfTest::FileContentsEqual(copyInput, payload) || ! SelfTest::FileContentsEqual(output, payload) ||
        CountLiveIdentityLessDiagnostics(operations, mixed.value(), L"delete.permanent.byName", outputMismatch, L"openHr=0x00000000 identityHr=0x8007051A") !=
            1u)
        return reject(L"the SMB result did not preserve the changed output and account for the unrelated deletions");
    AppendLog(L"Mixed SMB Delete removed two unrelated files and a folder during Copy, then rechecked and preserved the changed output.");

    // Report field names and the measured refusal. These are the provider's actual corroboration values.
    const auto changedFields = [](const FileSystemDeleteIdentity& before, const FileSystemDeleteIdentity& after)
    {
        const auto value = [](std::wstring_view record, std::wstring_view field) noexcept -> std::wstring_view
        {
            const size_t key = record.find(field);
            if (key == std::wstring_view::npos)
                return {};
            const size_t start = key + field.size();
            return record.substr(start, record.find(L'|', start) - start);
        };
        const std::wstring_view first(before.identity);
        const std::wstring_view second(after.identity);
        constexpr std::array fields{
            std::pair{L"|k=", L"kind"},
            std::pair{L"|a=", L"attributes"},
            std::pair{L"|s=", L"size"},
            std::pair{L"|w=", L"last-write"},
            std::pair{L"|c=", L"creation"},
            std::pair{L"|v=", L"volume-serial"},
            std::pair{L"|i=", L"file-index"},
            std::pair{L"|m=", L"manifest"},
            std::pair{L"|n=", L"membership"},
        };
        std::wstring result;
        for (const auto& [key, name] : fields)
        {
            if (value(first, key) != value(second, key))
            {
                if (! result.empty())
                    result.append(L",");
                result.append(name);
            }
        }
        return result;
    };
    const auto expectRefusal =
        [&](std::wstring_view test, const std::filesystem::path& path, const auto& change, const auto& survived, std::wstring_view requiredChange) noexcept
    {
        FileSystemDeleteIdentity before{};
        before.sizeBytes = sizeof(before);
        if (identityDelete->ResolveDeleteIdentity(path.c_str(), nullptr, &before) != S_OK)
            return reject(L"could not collect the expected facts for the refusal control");
        const auto id = scope.StartDelete({path}, false);
        if (! id.has_value())
            return reject(L"the changed-object Delete was not admitted");
        const auto question = scope.WaitForQuestion(id.value(), test);
        if (! question.has_value() || ! IsByNameCard(question.value()) || ! change())
            return reject(L"the fixture could not change while Permanent Delete consent waited");
        FileSystemDeleteIdentity after{};
        after.sizeBytes = sizeof(after);
        if (identityDelete->ResolveDeleteIdentity(path.c_str(), nullptr, &after) != S_OK ||
            ! scope.Answer(id.value(), question.value(), IdentityLessAction::PermanentDelete))
            return reject(L"could not resolve the changed facts or answer the owned question");
        const auto fields                  = changedFields(before, after);
        const auto* completion             = scope.WaitForEnd(id.value(), test);
        constexpr HRESULT revisionMismatch = HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        const auto assessed                = FindIdentityLessSummary(operations, id.value());
        const bool kept                    = survived();
        const bool refused =
            completion && completion->hr == revisionMismatch && assessed.has_value() &&
            CountIdentityLessIssues(assessed.value(), L"delete.confirmation.identityChanged", IdentityLessSeverity::Error, revisionMismatch) == 1u &&
            assessed->removedSourceCount == 0u && kept && fields.find(requiredChange) != std::wstring::npos;
        AppendLog(std::format(L"NAS {} changed fields={} status=0x{:08X} survived={} refused={}.",
                              test,
                              fields,
                              static_cast<unsigned long>(completion ? completion->hr : E_PENDING),
                              kept,
                              refused));
        return refused;
    };

    const auto touched = child / L"metadata-drift.bin";
    if (! WriteFilledTestFile(touched, 2048u, 0x43u) || ! expectRefusal(L"metadata-drift", touched, [&]() noexcept {
        return ShiftIdentityLessLastWrite(touched);
    }, [&]() noexcept { return FileSizeEquals(touched, 2048u); }, L"last-write"))
        return false;

    const auto replace = child / L"path-reuse.bin";
    const auto old     = child / L"path-reuse-original.bin";
    const auto newer   = child / L"path-reuse-replacement.bin";
    if (! WriteFilledTestFile(replace, 4096u, 0x51u) || ! WriteFilledTestFile(newer, 4096u, 0x52u) ||
        ! expectRefusal(L"same-kind-path-reuse", replace, [&]() noexcept {
        return MoveFileExW(replace.c_str(), old.c_str(), 0u) != FALSE && MoveFileExW(newer.c_str(), replace.c_str(), 0u) != FALSE;
    }, [&]() noexcept { return FileSizeEquals(replace, 4096u) && FileSizeEquals(old, 4096u); }, L"file-index"))
        return false;

    const auto grown    = child / L"changed-membership";
    const auto existing = grown / L"existing.bin";
    const auto pending  = grown / L".rs_tmp_added.bin";
    if (CreateDirectoryW(grown.c_str(), nullptr) == FALSE || ! WriteFilledTestFile(existing, 2048u, 0x61u) ||
        ! expectRefusal(L"membership-growth", grown, [&]() noexcept { return WriteFilledTestFile(pending, 1024u, 0x62u); }, [&]() noexcept {
        return FileSizeEquals(existing, 2048u) && FileSizeEquals(pending, 1024u);
    }, L"manifest"))
        return false;

    const auto changedKind  = child / L"changed-kind";
    const auto originalFile = child / L"changed-kind-original";
    const auto contents     = changedKind / L"keep.bin";
    if (! WriteFilledTestFile(changedKind, 1024u, 0x71u) ||
        ! expectRefusal(L"file-becomes-folder",
                        changedKind,
                        [&]() noexcept
    {
        return MoveFileExW(changedKind.c_str(), originalFile.c_str(), 0u) != FALSE && CreateDirectoryW(changedKind.c_str(), nullptr) != FALSE &&
               WriteFilledTestFile(contents, 1024u, 0x72u);
    },
                        [&]() noexcept { return FileSizeEquals(originalFile, 1024u) && FileSizeEquals(contents, 1024u); },
                        L"kind"))
        return false;

    Debug::Perf::Emit(L"FileOps.SelfTest.NasDeleteByName", L"bind=unsupported;index-corroborated;deleted=by-name;tree=pinned", 0u, 2u, 0u, S_OK);
    return true;
}

// I35 S4 (red-team HIGH, rounds 1 and 2): with queue mode on and a task running, a Delete by name of a
// shared folder is answered and queued; a Move of a local folder into that shared folder then starts in
// parallel. The Move sees the queued delete root by path: its question names the delete, says that the
// delete could remove what it writes there, defaults to Queue after these tasks and offers no Run at the
// same time; queued after it, the Move runs only once the delete ended, and the moved data survives.
[[nodiscard]] bool RunDeleteIdentityLessQueuedRootOverlapChecks(SelfTestState& state, std::wstring& skipped) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Identity-less queued root overlap: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");
    if (uncStatus == LoopbackShareStatus::Unreachable)
    {
        // The running task must hold another identity domain (the drive letter) than the share, so that
        // only its queue place, not the conservative interlock, keeps the delete waiting.
        skipped = L"The loopback administrative share is not reachable.";
        AppendLog(L"Identity-less queued root overlap: the loopback administrative share is not reachable; environment-gated case skipped.");
        return true;
    }
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path root = state.tempRoot / L"identity-less-queued-overlap";
    if (! RecreateEmptyDirectory(root / L"share" / L"old") || ! RecreateEmptyDirectory(root / L"local" / L"docs"))
        return reject(L"case root unavailable");
    const auto removeRoot                    = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location     = LoopbackShareAlias(root / L"share");
    const std::filesystem::path shared       = root / L"share" / L"old"; // the shared folder, through the drive letter
    const std::filesystem::path docs         = root / L"local" / L"docs";
    const std::filesystem::path payload      = docs / L"doc.bin";
    const std::filesystem::path movedPayload = shared / L"docs" / L"doc.bin";
    const std::filesystem::path keep         = shared / L"keep.bin";
    const std::filesystem::path hold         = root / L"local" / L"hold.bin";
    if (! WriteFilledTestFile(keep, 2048u, 0x41u) || ! WriteFilledTestFile(payload, 8192u, 0x42u) || ! WriteFilledTestFile(hold, 1024u, 0x43u))
        return reject(L"fixtures unavailable");
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");
    operations->ApplyQueueMode(true);

    QueuedByNameDelete fixture{};
    if (const std::wstring failure = StartQueuedByNameDelete(scope, hold, location / L"old", fixture); ! failure.empty())
        return reject(failure);

    // B: a Move of a local folder into the shared folder, run in parallel (not queued).
    const auto move = StartFileOperationAndGetId(operations,
                                                 FILESYSTEM_MOVE,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsLocal,
                                                 {docs},
                                                 location / L"old",
                                                 FILESYSTEM_FLAG_NONE,
                                                 false,
                                                 0u,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                 false,
                                                 state.fsLocal);
    if (! move.has_value())
        return reject(L"the Move into the shared folder was not admitted");
    scope.Track(move.value());
    const bool queuedBehindDelete    = scope.WaitForAutomaticOverlap(move.value(), fixture.deletion, L"Move waits behind the Delete");
    const bool moveEndedBeforeDelete = state.completedTasks.contains(move.value()) && ! state.completedTasks.contains(fixture.deletion);

    // T ends; D runs, and B after it when B queued behind it.
    std::vector<IdentityLessPrompt> deleteQuestions;
    const CompletedTaskInfo* deleteEnd = FinishQueuedByNameDelete(scope, fixture, &deleteQuestions);
    const CompletedTaskInfo* moveEnd   = scope.CancelQuestionsUntilEnd(move.value(), L"queued overlap Move");

    const bool sourceKept  = FileSizeEquals(payload, 8192u);
    const bool moved       = FileSizeEquals(movedPayload, 8192u);
    const HRESULT deleteHr = deleteEnd != nullptr ? deleteEnd->hr : E_PENDING;
    const HRESULT moveHr   = moveEnd != nullptr ? moveEnd->hr : E_PENDING;
    const std::wstring observed =
        std::format(L"queuedBehindDelete={} moveEndedBeforeDelete={} deleteHr=0x{:08X} moveHr=0x{:08X} sourceKept={} moved={} keep={} deleteQuestions={}",
                    queuedBehindDelete,
                    moveEndedBeforeDelete,
                    static_cast<unsigned long>(deleteHr),
                    static_cast<unsigned long>(moveHr),
                    sourceKept,
                    moved,
                    std::filesystem::exists(keep),
                    deleteQuestions.size());
    AppendLog(std::format(L"Identity-less queued root overlap: {}", observed));
    // B waited for the delete: the delete removed only what it was consented for, the moved data survives once.
    if (! queuedBehindDelete || moveEndedBeforeDelete || deleteEnd == nullptr || moveEnd == nullptr || deleteHr != S_OK || std::filesystem::exists(keep) ||
        sourceKept == moved)
        return reject(std::format(L"a task admitted after a queued delete by name did not respect its root: {}", observed));
    Debug::Perf::Emit(L"FileOps.SelfTest.IdentityLessQueuedRootOverlap", L"queued=after-delete;run-concurrently=not-offered", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 2 (pinned tree): the shared folder reached through another spelling (here the drive letter
// of the loopback share's folder) cannot be compared by path, so a Move into a subfolder there runs while
// the delete by name waits in the queue. The delete deletes only the tree it pinned: the moved entries change
// its listing, so it refuses (or stops partway), and the moved data survives.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeOtherSpellingChecks(SelfTestState& state, std::wstring& skipped) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, other spelling: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");
    if (uncStatus == LoopbackShareStatus::Unreachable)
    {
        skipped = L"The loopback administrative share is not reachable.";
        AppendLog(L"Pinned tree, other spelling: the loopback administrative share is not reachable; environment-gated case skipped.");
        return true;
    }
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path root = state.tempRoot / L"identity-less-other-spelling";
    if (! RecreateEmptyDirectory(root / L"share" / L"old" / L"Sub") || ! RecreateEmptyDirectory(root / L"local" / L"docs"))
        return reject(L"case root unavailable");
    const auto removeRoot                    = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location     = LoopbackShareAlias(root / L"share");
    const std::filesystem::path shared       = root / L"share" / L"old";
    const std::filesystem::path keep         = shared / L"keep.bin";
    const std::filesystem::path payload      = root / L"local" / L"docs" / L"doc.bin";
    const std::filesystem::path movedPayload = shared / L"Sub" / L"docs" / L"doc.bin";
    const std::filesystem::path hold         = root / L"local" / L"hold.bin";
    if (! WriteFilledTestFile(keep, 2048u, 0x51u) || ! WriteFilledTestFile(shared / L"Sub" / L"sub.bin", 1024u, 0x52u) ||
        ! WriteFilledTestFile(payload, 8192u, 0x53u) || ! WriteFilledTestFile(hold, 1024u, 0x54u))
        return reject(L"fixtures unavailable");
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");
    operations->ApplyQueueMode(true);

    QueuedByNameDelete fixture{};
    if (const std::wstring failure = StartQueuedByNameDelete(scope, hold, location / L"old", fixture); ! failure.empty())
        return reject(failure);

    // B: a Move into the drive-letter spelling of the delete's subfolder; nothing can relate the two paths.
    const auto move = StartFileOperationAndGetId(operations,
                                                 FILESYSTEM_MOVE,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsLocal,
                                                 {payload.parent_path()},
                                                 shared / L"Sub",
                                                 FILESYSTEM_FLAG_NONE,
                                                 false,
                                                 0u,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                 false,
                                                 state.fsLocal);
    if (! move.has_value())
        return reject(L"the Move into the other spelling was not admitted");
    scope.Track(move.value());
    std::vector<IdentityLessPrompt> moveQuestions;
    const CompletedTaskInfo* moveEnd = scope.CancelQuestionsUntilEnd(move.value(), L"other-spelling Move", &moveQuestions);
    const bool movedFirst            = moveEnd != nullptr && moveEnd->hr == S_OK && FileSizeEquals(movedPayload, 8192u);

    std::vector<IdentityLessPrompt> deleteQuestions;
    const CompletedTaskInfo* deleteEnd = FinishQueuedByNameDelete(scope, fixture, &deleteQuestions);
    const HRESULT deleteHr             = deleteEnd != nullptr ? deleteEnd->hr : E_PENDING;
    const bool movedIntact             = FileSizeEquals(movedPayload, 8192u);
    const std::wstring observed        = std::format(L"movedFirst={} moveQuestions={} deleteHr=0x{:08X} deleteQuestions={} movedIntact={} keep={}",
                                                     movedFirst,
                                                     moveQuestions.size(),
                                                     static_cast<unsigned long>(deleteHr),
                                                     deleteQuestions.size(),
                                                     movedIntact,
                                                     std::filesystem::exists(keep));
    AppendLog(std::format(L"Pinned tree, other spelling: {}", observed));
    if (! movedFirst || ! moveQuestions.empty() || deleteEnd == nullptr || SUCCEEDED(deleteHr) || ! movedIntact)
        return reject(std::format(L"the delete by name removed data moved in through another spelling: {}", observed));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeOtherSpelling", L"moved-first;delete-refused", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 2 (pinned tree): a parallel Pack publishes through a different spelling of the
// delete's subfolder. The queued delete must reject its changed tree and preserve the archive.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeArchiveWriterChecks(SelfTestState& state, std::wstring& skipped) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, archive writer: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");
    if (uncStatus == LoopbackShareStatus::Unreachable)
    {
        skipped = L"The loopback administrative share is not reachable.";
        AppendLog(L"Pinned tree, archive writer: the loopback administrative share is not reachable; environment-gated case skipped.");
        return true;
    }
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path root = state.tempRoot / L"identity-less-archive-writer";
    if (! RecreateEmptyDirectory(root / L"share" / L"old" / L"Sub") || ! RecreateEmptyDirectory(root / L"local" / L"pack-src"))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = LoopbackShareAlias(root / L"share");
    const std::filesystem::path shared   = root / L"share" / L"old";
    const std::filesystem::path archive  = shared / L"Sub" / L"packed.zip";
    const std::filesystem::path packSrc  = root / L"local" / L"pack-src";
    const std::filesystem::path hold     = root / L"local" / L"hold.bin";
    if (! WriteFilledTestFile(shared / L"keep.bin", 2048u, 0x61u) || ! WriteFilledTestFile(shared / L"Sub" / L"sub.bin", 1024u, 0x62u) ||
        ! WriteFilledTestFile(packSrc / L"packme.txt", 333u, 0x6Du) || ! WriteFilledTestFile(hold, 1024u, 0x63u))
        return reject(L"fixtures unavailable");
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");
    operations->ApplyQueueMode(true);

    QueuedByNameDelete fixture{};
    if (const std::wstring failure = StartQueuedByNameDelete(scope, hold, location / L"old", fixture); ! failure.empty())
        return reject(failure);

    // Pack, from the left pane, writes its archive into the delete's subfolder (drive-letter spelling).
    const std::optional<std::filesystem::path> leftBefore = folder->GetCurrentPath(FolderWindow::Pane::Left);
    const std::wstring leftPluginBefore(folder->GetFileSystemPluginId(FolderWindow::Pane::Left));
    const auto restorePane = wil::scope_exit([&]() noexcept
    {
        folder->DebugClearArchiveCommandOptionsForTest();
        static_cast<void>(folder->SetFileSystemPluginForPane(FolderWindow::Pane::Left, leftPluginBefore));
        if (leftBefore.has_value())
            folder->SetFolderPath(FolderWindow::Pane::Left, leftBefore.value());
    });
    if (FAILED(folder->SetFileSystemPluginForPane(FolderWindow::Pane::Left, kPluginIdLocal)))
        return reject(L"the left pane could not use the Local provider");
    folder->SetFolderPath(FolderWindow::Pane::Left, packSrc);
    const auto selected = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        folder->SetPaneSelectionByDisplayNamePredicate(FolderWindow::Pane::Left, [](std::wstring_view name) noexcept { return name == L"packme.txt"; });
        return folder->DebugGetSelectedCount(FolderWindow::Pane::Left) == 1u;
    },
        {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"archive writer selection"});
    if (! selected.conditionMet)
        return reject(L"the file to pack could not be selected in the left pane");
    FolderWindow::ArchiveCommandDebugOptions packOptions{};
    packOptions.archivePath = archive;
    packOptions.overwrite   = true;
    folder->DebugSetNextArchiveCommandOptionsForTest(packOptions);
    // Select Parallel for this submission. Existing queue participants keep their order and
    // the Pack task still goes through the mutation interlock.
    const bool queueNewTasks = operations->GetQueueNewTasks();
    operations->SetQueueNewTasks(false);
    folder->CommandPack(FolderWindow::Pane::Left);
    operations->SetQueueNewTasks(queueNewTasks);

    std::optional<FolderWindow::ArchiveCommandDebugResult> packResult;
    const auto packed = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        packResult = folder->DebugGetLastArchiveCommandResultForTest();
        return packResult.has_value();
    },
        {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"archive writer completion"});
    if (! packed.conditionMet || ! packResult.has_value() || FAILED(packResult->hr) || packResult->operation != L"pack" || packResult->archivePath != archive ||
        ! std::filesystem::exists(archive))
        return reject(std::format(L"Pack did not write its archive into the folder: completed={} hr=0x{:08X} exists={}",
                                  packed.conditionMet,
                                  packResult.has_value() ? static_cast<unsigned long>(packResult->hr) : 0ul,
                                  std::filesystem::exists(archive)));
    if (! scope.WaitUntilWaitingToEnter(fixture.deletion, L"delete still queued after archive publication"))
        return reject(L"the Delete did not stay queued until after the archive was published");
    std::error_code sizeError;
    const uintmax_t archiveBytes = std::filesystem::file_size(archive, sizeError);

    std::vector<IdentityLessPrompt> deleteQuestions;
    const CompletedTaskInfo* deleteEnd = FinishQueuedByNameDelete(scope, fixture, &deleteQuestions);
    const HRESULT deleteHr             = deleteEnd != nullptr ? deleteEnd->hr : E_PENDING;
    std::error_code afterError;
    const bool archiveIntact = ! sizeError && std::filesystem::exists(archive) && std::filesystem::file_size(archive, afterError) == archiveBytes;
    const std::wstring observed =
        std::format(L"deleteHr=0x{:08X} deleteQuestions={} archiveIntact={}", static_cast<unsigned long>(deleteHr), deleteQuestions.size(), archiveIntact);
    AppendLog(std::format(L"Pinned tree, archive writer: {}", observed));
    if (deleteEnd == nullptr || SUCCEEDED(deleteHr) || ! archiveIntact)
        return reject(std::format(L"the delete by name removed an archive Pack wrote into its tree: {}", observed));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeArchiveWriter", L"pack-into-subfolder;delete-refused", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 2: while the by-name card waits, the delete is already visible to later tasks (its
// registration is published before the card): a Copy into its folder is asked, with the by-name problem and
// no Run at the same time. Data added deep in the tree while the card waits changes the pinned listing, so
// the answer's re-check refuses with ERROR_REVISION_MISMATCH and nothing is deleted.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeCardPendingChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, card pending: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-card-pending";
    if (! RecreateEmptyDirectory(root / L"share" / L"old" / L"Sub") || ! RecreateEmptyDirectory(root / L"local"))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path share    = root / L"share";
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(share) : share;
    const std::filesystem::path shared   = share / L"old";
    const std::filesystem::path incoming = root / L"local" / L"incoming.bin";
    const std::filesystem::path deep     = shared / L"Sub" / L"deep.bin";
    if (! WriteFilledTestFile(shared / L"a.bin", 2048u, 0x71u) || ! WriteFilledTestFile(shared / L"Sub" / L"b.bin", 1024u, 0x72u) ||
        ! WriteFilledTestFile(incoming, 4096u, 0x73u))
        return reject(L"fixtures unavailable");
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");

    const auto deletion = scope.StartDelete({location / L"old"}, false);
    if (! deletion.has_value())
        return reject(L"the delete by name was not admitted");
    const auto card = scope.WaitForQuestion(deletion.value(), L"card-pending card");
    if (! card.has_value() || ! IsByNameCard(card.value()))
        return reject(std::format(L"the delete by name did not ask its card: {}", DescribeIdentityLessPrompt(card)));

    // 1. A Copy into the folder while the card waits is asked about the delete; Don't start ends it.
    const auto copy = StartFileOperationAndGetId(operations,
                                                 FILESYSTEM_COPY,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsLocal,
                                                 {incoming},
                                                 location / L"old" / L"Sub",
                                                 FILESYSTEM_FLAG_NONE,
                                                 false,
                                                 0u,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                 false,
                                                 state.fsLocal);
    if (! copy.has_value())
        return reject(L"the Copy into the folder was not admitted");
    scope.Track(copy.value());
    const bool copyQueued = scope.WaitForAutomaticOverlap(copy.value(), deletion.value(), L"Copy waits behind the pending Delete");
    if (auto* task = operations->FindTask(copy.value()))
        task->RequestCancel();
    const CompletedTaskInfo* copyEnd = scope.CancelQuestionsUntilEnd(copy.value(), L"card-pending Copy");
    const bool copiedIn              = std::filesystem::exists(shared / L"Sub" / incoming.filename());

    // 2. Data added deep in the tree while the card waits; then Delete by name.
    if (! WriteFilledTestFile(deep, 512u, 0x74u) || ! scope.Answer(deletion.value(), card.value(), IdentityLessAction::PermanentDelete))
        return reject(L"the deep change or the answer could not be made");
    const CompletedTaskInfo* deleteEnd = scope.CancelQuestionsUntilEnd(deletion.value(), L"card-pending delete");
    const auto summary                 = FindIdentityLessSummary(operations, deletion.value());
    const bool refused =
        deleteEnd != nullptr && deleteEnd->hr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) && summary.has_value() &&
        CountIdentityLessIssues(
            summary.value(), L"delete.confirmation.identityChanged", IdentityLessSeverity::Error, HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH)) == 1u;
    const bool kept             = FileSizeEquals(shared / L"a.bin", 2048u) && FileSizeEquals(shared / L"Sub" / L"b.bin", 1024u) && FileSizeEquals(deep, 512u);
    const std::wstring observed = std::format(L"copyQueued={} copyHr=0x{:08X} copiedIn={} deleteHr=0x{:08X} refused={} kept={}",
                                              copyQueued,
                                              copyEnd != nullptr ? static_cast<unsigned long>(copyEnd->hr) : 0ul,
                                              copiedIn,
                                              deleteEnd != nullptr ? static_cast<unsigned long>(deleteEnd->hr) : 0ul,
                                              refused,
                                              kept);
    AppendLog(std::format(L"Pinned tree, card pending: {}", observed));
    if (! copyQueued || copyEnd == nullptr || copyEnd->hr != HRESULT_FROM_WIN32(ERROR_CANCELLED) || copiedIn || ! refused || ! kept)
        return reject(std::format(L"the delete by name was not visible while its card waited, or deleted a tree that changed: {}", observed));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeCardPending", L"later-task-asked;deep-change-refused", 0u, 2u, 0u, S_OK);
    return true;
}

// Arms the provider pause of a delete by name of exactly `providerRoot`: the next one stops after the check of its
// listing, before its first deletion, until RELEASE is set (or the scaled deadline passes).
[[nodiscard]] bool ArmIdentityLessByNamePause(const std::filesystem::path& providerRoot) noexcept
{
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessByNamePauseEnteredEnv.data(), nullptr));
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessByNamePauseReleaseEnv.data(), nullptr));
    const auto timeoutMs = std::chrono::duration_cast<std::chrono::milliseconds>(SelfTest::Scale(kIdentityLessWait)).count();
    return SetEnvironmentVariableW(kIdentityLessByNamePauseTimeoutEnv.data(), std::to_wstring(timeoutMs).c_str()) != FALSE &&
           SetEnvironmentVariableW(kIdentityLessByNamePauseRootEnv.data(), providerRoot.c_str()) != FALSE;
}

// Waits until the armed provider pause holds the delete (or the task ended without reaching it).
[[nodiscard]] bool WaitIdentityLessByNamePause(SelfTestState& state, uint64_t taskId, std::wstring_view what) noexcept
{
    const auto paused = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return GetEnvVarTrimmed(kIdentityLessByNamePauseEnteredEnv) == L"1" || state.completedTasks.contains(taskId);
    }, {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = what});
    return paused.conditionMet && GetEnvVarTrimmed(kIdentityLessByNamePauseEnteredEnv) == L"1";
}

[[nodiscard]] std::wstring DescribeItemReceipt(const std::optional<FileSystemItemMutationResult>& receipt)
{
    if (! receipt.has_value())
        return L"<none>";
    return std::format(L"known={} committed={} present={}", receipt->outcomeKnown, receipt->mutationCommitted, receipt->originalStillPresent);
}

[[nodiscard]] bool IsPartialTreeReceipt(const std::optional<FileSystemItemMutationResult>& receipt) noexcept
{
    return receipt.has_value() && receipt->outcomeKnown == TRUE && receipt->mutationCommitted == TRUE && receipt->originalStillPresent == TRUE;
}

[[nodiscard]] bool IsKeptReceipt(const std::optional<FileSystemItemMutationResult>& receipt) noexcept
{
    return receipt.has_value() && receipt->outcomeKnown == TRUE && receipt->mutationCommitted == FALSE && receipt->originalStillPresent == TRUE;
}

// I35 S4 round 2 (pinned tree): a file another program writes into the tree after the delete's last listing
// (a provider pause between that listing's check and the first deletion) is not in the listing, so it
// survives: the delete removes the listed entries, cannot remove the folder that still holds the new file,
// and reports a partial delete (the committed, original-present receipt), never "kept" for everything.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeConcurrentWriterChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, concurrent writer: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-concurrent-writer";
    if (! RecreateEmptyDirectory(root / L"old" / L"Sub"))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    const std::filesystem::path shared   = root / L"old";
    const std::filesystem::path late     = shared / L"Sub" / L"late.bin";
    if (! WriteFilledTestFile(shared / L"a.bin", 2048u, 0x81u) || ! WriteFilledTestFile(shared / L"Sub" / L"b.bin", 1024u, 0x82u))
        return reject(L"fixtures unavailable");
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");
    if (! ArmIdentityLessByNamePause(location / L"old"))
        return reject(L"the provider pause could not be armed");

    const auto deletion = scope.StartDelete({location / L"old"}, false);
    if (! deletion.has_value())
        return reject(L"the delete by name was not admitted");
    const auto card = scope.WaitForQuestion(deletion.value(), L"concurrent writer card");
    if (! card.has_value() || ! IsByNameCard(card.value()) || ! scope.Answer(deletion.value(), card.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the delete by name did not ask its card: {}", DescribeIdentityLessPrompt(card)));
    const auto paused       = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return GetEnvVarTrimmed(kIdentityLessByNamePauseEnteredEnv) == L"1" || state.completedTasks.contains(deletion.value());
    }, {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"concurrent writer pause"});
    const bool enteredPause = paused.conditionMet && GetEnvVarTrimmed(kIdentityLessByNamePauseEnteredEnv) == L"1";
    const bool wroteLate    = enteredPause && WriteFilledTestFile(late, 777u, 0x83u);
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessByNamePauseReleaseEnv.data(), L"1"));
    if (! enteredPause || ! wroteLate)
        return reject(std::format(L"the delete never paused between its listing and its deletions (entered={} wrote={})", enteredPause, wroteLate));

    std::vector<IdentityLessPrompt> deleteQuestions;
    const CompletedTaskInfo* deleteEnd = scope.CancelQuestionsUntilEnd(deletion.value(), L"concurrent writer delete", &deleteQuestions);
    std::vector<IdentityLessDiagnostic> entries;
    operations->CollectDiagnostics(entries);
    // The item failed: one Error that names how much of the listing was deleted (2 of its 3 entries).
    const size_t partialNotes   = static_cast<size_t>(std::ranges::count_if(entries,
                                                                            [&](const IdentityLessDiagnostic& entry) noexcept
    {
        return entry.taskId == deletion.value() && entry.category == L"delete.permanent.byName" && entry.severity == IdentityLessSeverity::Error &&
               entry.message.find(L"deleting 2 of the 3 items") != std::wstring::npos;
    }));
    const auto receipt          = TakeFileOpsItemReceiptForSelfTest(deletion.value(), 0u);
    const bool lateKept         = FileSizeEquals(late, 777u);
    const bool listedRemoved    = ! std::filesystem::exists(shared / L"a.bin") && ! std::filesystem::exists(shared / L"Sub" / L"b.bin");
    const bool foldersKept      = std::filesystem::is_directory(shared) && std::filesystem::is_directory(shared / L"Sub");
    const std::wstring observed = std::format(L"deleteHr=0x{:08X} questions={} lateKept={} listedRemoved={} foldersKept={} partialNotes={} receipt=[{}]",
                                              deleteEnd != nullptr ? static_cast<unsigned long>(deleteEnd->hr) : 0ul,
                                              deleteQuestions.size(),
                                              lateKept,
                                              listedRemoved,
                                              foldersKept,
                                              partialNotes,
                                              DescribeItemReceipt(receipt));
    AppendLog(std::format(L"Pinned tree, concurrent writer: {}", observed));
    if (deleteEnd == nullptr || SUCCEEDED(deleteEnd->hr) || ! lateKept || ! listedRemoved || ! foldersKept || partialNotes == 0u ||
        ! IsPartialTreeReceipt(receipt))
        return reject(std::format(L"a file written after the listing was not kept, or the partial delete was not reported: {}", observed));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeConcurrentWriter", L"late-file-kept;partial", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 2: a folder holding more entries than the by-name budget (a test-only budget of 2 here) is
// not deleted by name: no card, the task fails at Preparing with a plain reason, nothing is deleted.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeBudgetChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, budget: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-budget";
    if (! RecreateEmptyDirectory(root / L"big"))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    for (unsigned int index = 0u; index < 4u; ++index)
    {
        if (! WriteFilledTestFile(root / L"big" / std::format(L"f{}.bin", index), 512u, static_cast<uint8_t>(0x90u + index)))
            return reject(L"fixtures unavailable");
    }
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location) || SetEnvironmentVariableW(kIdentityLessByNameEntryBudgetEnv.data(), L"2") == FALSE)
        return reject(L"the identity-less injection or the test budget could not be configured");

    const auto deletion = scope.StartDelete({location / L"big"}, false);
    if (! deletion.has_value())
        return reject(L"the over-budget Delete was not admitted");
    const auto question = scope.WaitForQuestion(deletion.value(), L"over-budget Delete");
    if (question.has_value())
    {
        static_cast<void>(scope.CancelQuestionsUntilEnd(deletion.value(), L"over-budget Delete question"));
        return reject(std::format(L"a folder over the by-name budget was offered a delete by name: {}", DescribeIdentityLessPrompt(question)));
    }
    const CompletedTaskInfo* deleteEnd = scope.WaitForEnd(deletion.value(), L"over-budget Delete");
    const auto summary                 = FindIdentityLessSummary(operations, deletion.value());
    const bool reasoned = summary.has_value() && std::ranges::any_of(summary->issueDiagnostics, [](const IdentityLessDiagnostic& issue) noexcept {
        return issue.category == L"preparation.deleteRoot.byName" && issue.status == HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_QUOTA) &&
               issue.userText.messageId != 0u;
    });
    bool kept           = true;
    for (unsigned int index = 0u; index < 4u; ++index)
        kept = kept && FileSizeEquals(root / L"big" / std::format(L"f{}.bin", index), 512u);
    if (deleteEnd == nullptr || deleteEnd->hr != HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_QUOTA) || ! reasoned || ! kept)
        return reject(std::format(L"a folder over the by-name budget was not refused with its reason: hr=0x{:08X} reasoned={} kept={} issues=[{}]",
                                  deleteEnd != nullptr ? static_cast<unsigned long>(deleteEnd->hr) : 0ul,
                                  reasoned,
                                  kept,
                                  summary.has_value() ? DescribeIdentityLessIssues(summary.value()) : std::wstring(L"<no summary>")));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeBudget", L"over-budget-refused", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 3: a listed entry that changes, or disappears, between the delete's last listing and its own
// deletion (the provider pause) stops the delete with ERROR_REVISION_MISMATCH before anything is deleted: the
// rest of the tree is kept, the stop says nothing was deleted, and the item's receipt is a known non-commit.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeChangedEntryChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, changed entry: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-changed-entry";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    bool keepAclEvidence                 = false;
    const auto removeRoot                = wil::scope_exit([&]() noexcept
    {
        if (keepAclEvidence)
            state.retainTempRootOnFailure = true;
        else
            static_cast<void>(SelfTest::RemoveAll(root));
    });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");

    for (const unsigned int variantIndex : {0u, 1u, 2u, 3u})
    {
        const bool missing               = variantIndex == 1u;
        const bool readonlyChange        = variantIndex == 2u;
        const bool changedKind           = variantIndex == 3u;
        const std::wstring_view variant  = missing          ? L"missing"
                                           : readonlyChange ? L"readonly-changed"
                                           : changedKind    ? L"listed-file-becomes-folder"
                                                            : L"changed";
        const std::filesystem::path tree = root / variant;
        const std::filesystem::path file = tree / L"Sub" / L"b.bin";
        const auto parkedFile            = root / L"listed-file-original.bin";
        const auto nestedPayload         = file / L"keep.bin";
        if (! RecreateEmptyDirectory(tree / L"Sub") || ! WriteFilledTestFile(file, 2048u, 0xA1u) || ! ArmIdentityLessByNamePause(location / variant))
            return reject(std::format(L"{}: fixture or provider pause unavailable", variant));
        const auto deletion = scope.StartDelete({location / variant}, false);
        if (! deletion.has_value())
            return reject(std::format(L"{}: the delete by name was not admitted", variant));
        const auto card = scope.WaitForQuestion(deletion.value(), L"changed entry card");
        if (! card.has_value() || ! IsByNameCard(card.value()) || ! scope.Answer(deletion.value(), card.value(), IdentityLessAction::PermanentDelete))
            return reject(std::format(L"{}: the delete by name did not ask its card: {}", variant, DescribeIdentityLessPrompt(card)));
        const bool paused = WaitIdentityLessByNamePause(state, deletion.value(), L"changed entry pause");
        bool changed      = false;
        std::error_code ec;
        if (paused)
            changed = missing          ? std::filesystem::remove(file, ec)
                      : readonlyChange ? SetFileAttributesW(file.c_str(), FILE_ATTRIBUTE_READONLY) != FALSE
                      : changedKind    ? MoveFileExW(file.c_str(), parkedFile.c_str(), 0u) != FALSE && CreateDirectoryW(file.c_str(), nullptr) != FALSE &&
                                             WriteFilledTestFile(nestedPayload, 1024u, 0xA3u)
                                       : WriteFilledTestFile(file, 999u, 0xA2u);
        const auto restoreReadonly = wil::scope_exit([&]() noexcept
        {
            if (readonlyChange && std::filesystem::exists(file, ec))
                static_cast<void>(SetFileAttributesW(file.c_str(), FILE_ATTRIBUTE_NORMAL));
        });
        static_cast<void>(SetEnvironmentVariableW(kIdentityLessByNamePauseReleaseEnv.data(), L"1"));
        if (! paused || ! changed)
            return reject(std::format(L"{}: the delete never paused before its deletions, or the entry could not be changed (paused={})", variant, paused));
        const CompletedTaskInfo* deleteEnd = scope.CancelQuestionsUntilEnd(deletion.value(), L"changed entry delete");
        const auto receipt                 = TakeFileOpsItemReceiptForSelfTest(deletion.value(), 0u);
        const size_t refusals              = CountLiveIdentityLessDiagnostics(
            operations, deletion.value(), L"delete.permanent.byName", HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH), L"nothing was deleted");
        const bool kept =
            std::filesystem::is_directory(tree / L"Sub") && (missing       ? ! std::filesystem::exists(file)
                                                             : changedKind ? FileSizeEquals(parkedFile, 2048u) && FileSizeEquals(nestedPayload, 1024u)
                                                                           : FileSizeEquals(file, readonlyChange ? 2048u : 999u));
        const std::wstring observed = std::format(L"{}: deleteHr=0x{:08X} refusals={} kept={} receipt=[{}]",
                                                  variant,
                                                  deleteEnd != nullptr ? static_cast<unsigned long>(deleteEnd->hr) : 0ul,
                                                  refusals,
                                                  kept,
                                                  DescribeItemReceipt(receipt));
        AppendLog(std::format(L"Pinned tree, changed entry: {}", observed));
        if (deleteEnd == nullptr || SUCCEEDED(deleteEnd->hr) || refusals == 0u || ! kept || ! IsKeptReceipt(receipt))
            return reject(std::format(L"a listed entry that changed after the listing did not stop the delete with nothing deleted: {}", observed));
    }

    // Keep an ordinary selected folder's kind after consent, even when its old name is now a junction.
    const auto selected      = root / L"selected-folder";
    const auto parked        = root / L"selected-original";
    const auto outwardTarget = root / L"separate-target";
    if (! IdentityLessCaseScope::MakeIdentityLess(root) || ! RecreateEmptyDirectory(selected) || ! RecreateEmptyDirectory(outwardTarget) ||
        ! WriteFilledTestFile(selected / L"before.bin", 512u, 0xD1u) || ! WriteFilledTestFile(outwardTarget / L"keep.bin", 512u, 0xD2u))
        return reject(L"selected-folder junction control could not seed its fixtures");
    const auto junctionDelete = scope.StartDelete({selected}, false);
    if (! junctionDelete)
        return reject(L"selected-folder junction control was not admitted");
    const auto junctionQuestion = scope.WaitForQuestion(junctionDelete.value(), L"selected-folder junction control");
    if (! junctionQuestion || ! IsByNameCard(junctionQuestion.value()) || MoveFileExW(selected.c_str(), parked.c_str(), 0u) == FALSE ||
        ! TryCreateJunction(selected, outwardTarget) || ! scope.Answer(junctionDelete.value(), junctionQuestion.value(), IdentityLessAction::PermanentDelete))
        return reject(L"could not replace the selected folder with the owned junction before the answer");
    const auto* junctionRefused    = scope.WaitForEnd(junctionDelete.value(), L"changed selected folder");
    const DWORD junctionAttributes = GetFileAttributesW(selected.c_str());
    if (! junctionRefused || junctionRefused->hr != HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) || junctionAttributes == INVALID_FILE_ATTRIBUTES ||
        (junctionAttributes & FILE_ATTRIBUTE_REPARSE_POINT) == 0u || ! FileSizeEquals(parked / L"before.bin", 512u) ||
        ! FileSizeEquals(outwardTarget / L"keep.bin", 512u) || RemoveDirectoryW(selected.c_str()) == FALSE)
        return reject(L"the replaced selected folder did not retain both the junction and the original data");
    AppendLog(L"Identity-less selected folder changed to a junction and Permanent Delete refused it with 0x8007051A.");
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the remaining changed-entry controls could not restore their identity-less scope");

    // The listed child's exact DELETE handle needs WRITE_ATTRIBUTES only for a
    // readonly clear/rollback. Restore the original DACL on any surviving object
    // after the worker is quiet, verifying the same file identity first.
    for (const bool readonly : {false, true})
    {
        const std::filesystem::path tree = root / (readonly ? L"acl-readonly" : L"acl-plain");
        const std::filesystem::path file = tree / L"child.bin";
        if (! RecreateEmptyDirectory(tree) || ! WriteFilledTestFile(file, 512u, 0xB1u) ||
            (readonly && ! SetFileAttributesW(file.c_str(), FILE_ATTRIBUTE_READONLY)))
            return reject(L"ACL fixture could not be seeded");

        wil::unique_handle authority(CreateFileW(file.c_str(),
                                                 READ_CONTROL | WRITE_DAC | FILE_READ_ATTRIBUTES,
                                                 FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                 nullptr,
                                                 OPEN_EXISTING,
                                                 FILE_FLAG_OPEN_REPARSE_POINT,
                                                 nullptr));
        BY_HANDLE_FILE_INFORMATION originalFacts{};
        PSECURITY_DESCRIPTOR rawDescriptor       = nullptr;
        PACL originalDacl                        = nullptr;
        constexpr SECURITY_INFORMATION readParts = OWNER_SECURITY_INFORMATION | GROUP_SECURITY_INFORMATION | DACL_SECURITY_INFORMATION;
        if (! authority || ! GetFileInformationByHandle(authority.get(), &originalFacts) ||
            (originalFacts.dwFileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0u ||
            (originalFacts.nFileIndexHigh == 0u && originalFacts.nFileIndexLow == 0u) ||
            GetSecurityInfo(authority.get(), SE_FILE_OBJECT, readParts, nullptr, nullptr, &originalDacl, nullptr, &rawDescriptor) != ERROR_SUCCESS)
            return reject(L"ACL fixture identity or original DACL unavailable");
        wil::unique_hlocal_ptr<void> originalSecurity(rawDescriptor);
        SECURITY_DESCRIPTOR_CONTROL originalControl{};
        DWORD revision = 0u;
        if (! originalSecurity || ! originalDacl || ! IsValidAcl(originalDacl) || ! IsValidSecurityDescriptor(originalSecurity.get()) ||
            ! GetSecurityDescriptorControl(originalSecurity.get(), &originalControl, &revision))
            return reject(L"ACL fixture original DACL is invalid");
        // Private recovery evidence is beside, never inside, the selected
        // tree; each snapshot is exclusive, flushed and verified before mutation.
        // HandleIo supplies the shared byte transfer; this local fixture owns
        // exclusive creation, durable flush and exact private-evidence readback.
        const auto backupRecord = [&](const std::filesystem::path& path, const void* bytes, size_t length) noexcept -> bool
        {
            wil::unique_hfile output(
                CreateFileW(path.c_str(), GENERIC_WRITE, 0u, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL | FILE_FLAG_WRITE_THROUGH, nullptr));
            if (! output || FAILED(Common::HandleIo::WriteAll(output.get(), bytes, length)) || FlushFileBuffers(output.get()) == FALSE)
                return false;
            output.reset();
            wil::unique_hfile input(CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
            LARGE_INTEGER actualSize{};
            std::vector<std::byte> readback(length);
            return input && GetFileSizeEx(input.get(), &actualSize) != FALSE && actualSize.QuadPart >= 0 &&
                   static_cast<uint64_t>(actualSize.QuadPart) == length && SUCCEEDED(Common::HandleIo::ReadExact(input.get(), readback)) &&
                   (length == 0u || std::memcmp(readback.data(), bytes, length) == 0);
        };
        bool aclVariantSucceeded         = false;
        const auto retainBackupOnFailure = wil::scope_exit([&]() noexcept
        {
            if (! aclVariantSucceeded)
            {
                keepAclEvidence               = true;
                state.retainTempRootOnFailure = true;
            }
        });
        const auto backupSnapshot        = [&](std::wstring_view stage) noexcept -> bool
        {
            const DWORD descriptorSize = GetSecurityDescriptorLength(originalSecurity.get());
            if ((originalControl & SE_SELF_RELATIVE) == 0u || descriptorSize == 0u)
                return false;
            std::vector<std::byte> descriptorDigest;
            std::vector<std::byte> daclDigest;
            const auto descriptorBytes = std::span<const std::byte>(static_cast<const std::byte*>(originalSecurity.get()), descriptorSize);
            const auto daclBytes       = std::span<const std::byte>(reinterpret_cast<const std::byte*>(originalDacl), originalDacl->AclSize);
            if (! Common::Crypto::ComputeContentDigest(Common::Crypto::ContentDigestAlgorithm::Sha256, descriptorBytes, descriptorDigest) ||
                ! Common::Crypto::ComputeContentDigest(Common::Crypto::ContentDigestAlgorithm::Sha256, daclBytes, daclDigest))
                return false;
            const std::string manifest = std::format("schema=1\ncontrol={}\nrevision={}\ndescriptor_bytes={}\ndacl_bytes={}\n"
                                                     "descriptor_sha256={}\ndacl_sha256={}\n",
                                                     originalControl,
                                                     revision,
                                                     descriptorSize,
                                                     originalDacl->AclSize,
                                                     Common::Crypto::EncodeHexDigest(descriptorDigest),
                                                     Common::Crypto::EncodeHexDigest(daclDigest));
            const std::wstring prefix  = std::format(L"acl-{}-{}", readonly ? L"readonly" : L"plain", stage);
            return backupRecord(root / (prefix + L".sd"), descriptorBytes.data(), descriptorBytes.size()) &&
                   backupRecord(root / (prefix + L".txt"), manifest.data(), manifest.size());
        };
        if (! backupSnapshot(L"raw-creation"))
            return reject(L"ACL fixture could not durably save its raw creation descriptor");
        const auto* rawDaclStart = reinterpret_cast<const std::byte*>(originalDacl);
        const std::vector<std::byte> rawDaclBytes(rawDaclStart, rawDaclStart + originalDacl->AclSize);
        AppendLog(std::format(L"Pinned tree ACL raw-creation saved: control={} daclBytes={} readonly={}.", originalControl, rawDaclBytes.size(), readonly));

        // This is initialization of a newly created test object, not restoration
        // of a caller's ACL: retain its ACEs and protection, then snapshot the
        // filesystem's resulting inheritance model as the fault-cycle baseline.
        const SECURITY_INFORMATION initializeParts =
            DACL_SECURITY_INFORMATION |
            ((originalControl & SE_DACL_PROTECTED) != 0u ? PROTECTED_DACL_SECURITY_INFORMATION : UNPROTECTED_DACL_SECURITY_INFORMATION);
        const DWORD initializeError = SetSecurityInfo(authority.get(), SE_FILE_OBJECT, initializeParts, nullptr, nullptr, originalDacl, nullptr);
        if (initializeError != ERROR_SUCCESS)
        {
            AppendLog(std::format(L"Pinned tree ACL seed initialization failed (error={}).", initializeError));
            return reject(L"ACL fixture seed initialization failed");
        }
        originalSecurity.reset();
        rawDescriptor         = nullptr;
        originalDacl          = nullptr;
        const DWORD seedQuery = GetSecurityInfo(authority.get(), SE_FILE_OBJECT, readParts, nullptr, nullptr, &originalDacl, nullptr, &rawDescriptor);
        originalSecurity.reset(rawDescriptor);
        if (seedQuery != ERROR_SUCCESS || ! originalSecurity || ! originalDacl || ! IsValidAcl(originalDacl) ||
            ! IsValidSecurityDescriptor(originalSecurity.get()) || ! GetSecurityDescriptorControl(originalSecurity.get(), &originalControl, &revision) ||
            ! backupSnapshot(L"seeded-baseline"))
            return reject(L"ACL fixture seeded baseline unavailable or not durably saved");
        if (originalDacl->AclSize != rawDaclBytes.size() || std::memcmp(originalDacl, rawDaclBytes.data(), rawDaclBytes.size()) != 0)
            return reject(L"ACL fixture seed changed the raw creation DACL bytes");
        AppendLog(std::format(L"Pinned tree ACL seeded-baseline saved: control={} daclBytes={} rawDaclMatches=true readonly={}.",
                              originalControl,
                              originalDacl->AclSize,
                              readonly));
        {
            wil::unique_handle deleteRead(CreateFileW(file.c_str(),
                                                      DELETE | FILE_READ_ATTRIBUTES,
                                                      FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                      nullptr,
                                                      OPEN_EXISTING,
                                                      FILE_FLAG_OPEN_REPARSE_POINT,
                                                      nullptr));
            wil::unique_handle attributeWrite(CreateFileW(file.c_str(),
                                                          FILE_WRITE_ATTRIBUTES,
                                                          FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                          nullptr,
                                                          OPEN_EXISTING,
                                                          FILE_FLAG_OPEN_REPARSE_POINT,
                                                          nullptr));
            if (! deleteRead || ! attributeWrite)
                return reject(L"ACL fixture seeded baseline did not grant the intended delete/read and attribute-write access");
        }
        AppendLog(std::format(L"Pinned tree ACL pre-denial snapshot: descriptorBytes={} daclBytes={} readonly={}.",
                              GetSecurityDescriptorLength(originalSecurity.get()),
                              originalDacl->AclSize,
                              readonly));
        const SECURITY_INFORMATION restoreParts =
            DACL_SECURITY_INFORMATION |
            ((originalControl & SE_DACL_PROTECTED) != 0u ? PROTECTED_DACL_SECURITY_INFORMATION : UNPROTECTED_DACL_SECURITY_INFORMATION);
        std::array<std::byte, SECURITY_MAX_SID_SIZE> sidBuffer{};
        DWORD sidBytes = static_cast<DWORD>(sidBuffer.size());
        if (! CreateWellKnownSid(WinWorldSid, nullptr, sidBuffer.data(), &sidBytes))
            return reject(L"ACL fixture SID unavailable");
        EXPLICIT_ACCESSW denial{};
        denial.grfAccessPermissions = FILE_WRITE_ATTRIBUTES;
        denial.grfAccessMode        = DENY_ACCESS;
        denial.grfInheritance       = NO_INHERITANCE;
        denial.Trustee.TrusteeForm  = TRUSTEE_IS_SID;
        denial.Trustee.TrusteeType  = TRUSTEE_IS_WELL_KNOWN_GROUP;
        denial.Trustee.ptstrName    = reinterpret_cast<wchar_t*>(sidBuffer.data());
        PACL deniedRaw              = nullptr;
        const DWORD mergeError      = SetEntriesInAclW(1u, &denial, originalDacl, &deniedRaw);
        wil::unique_hlocal_ptr<ACL> deniedDacl(deniedRaw);
        if (mergeError != ERROR_SUCCESS || ! deniedDacl)
            return reject(L"ACL fixture could not deny attribute writes");
        const DWORD denyError = SetSecurityInfo(authority.get(), SE_FILE_OBJECT, restoreParts, nullptr, nullptr, deniedDacl.get(), nullptr);
        if (denyError != ERROR_SUCCESS)
        {
            AppendLog(std::format(L"Pinned tree ACL denial failed; original backup retained (error={}).", denyError));
            return reject(L"ACL fixture could not deny attribute writes");
        }
        authority.reset(); // Do not keep a delete-pending child alive during the walk.

        bool securityChanged  = true;
        const auto restoreAcl = [&]() noexcept -> bool
        {
            if (! securityChanged)
                return true;
            std::error_code existenceError;
            const bool exists = std::filesystem::exists(file, existenceError);
            if (existenceError)
            {
                AppendLog(std::format(L"Pinned tree ACL restore: existence query failed (error={}).", existenceError.value()));
                return false;
            }
            if (! exists)
            {
                securityChanged = false; // The selected object was deleted, not replaced.
                return true;
            }
            wil::unique_handle current(CreateFileW(file.c_str(),
                                                   READ_CONTROL | WRITE_DAC | FILE_READ_ATTRIBUTES,
                                                   FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                   nullptr,
                                                   OPEN_EXISTING,
                                                   FILE_FLAG_OPEN_REPARSE_POINT,
                                                   nullptr));
            if (! current)
            {
                const DWORD error = GetLastError();
                AppendLog(std::format(L"Pinned tree ACL restore: open failed (error={}).", error));
                return false;
            }
            BY_HANDLE_FILE_INFORMATION facts{};
            if (! GetFileInformationByHandle(current.get(), &facts))
            {
                const DWORD error = GetLastError();
                AppendLog(std::format(L"Pinned tree ACL restore: identity query failed (error={}).", error));
                return false;
            }
            const bool reparse      = (facts.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT) != 0u;
            const bool sameIdentity = facts.dwVolumeSerialNumber == originalFacts.dwVolumeSerialNumber &&
                                      facts.nFileIndexHigh == originalFacts.nFileIndexHigh && facts.nFileIndexLow == originalFacts.nFileIndexLow;
            if (reparse || ! sameIdentity)
            {
                AppendLog(std::format(L"Pinned tree ACL restore: identity refused (reparse={} sameIdentity={}).", reparse, sameIdentity));
                return false;
            }
            const DWORD setError = SetSecurityInfo(current.get(), SE_FILE_OBJECT, restoreParts, nullptr, nullptr, originalDacl, nullptr);
            if (setError != ERROR_SUCCESS)
            {
                AppendLog(std::format(L"Pinned tree ACL restore: SetSecurityInfo failed (error={}).", setError));
                return false;
            }
            PSECURITY_DESCRIPTOR restoredRaw = nullptr;
            PACL restoredDacl                = nullptr;
            const DWORD query = GetSecurityInfo(current.get(), SE_FILE_OBJECT, readParts, nullptr, nullptr, &restoredDacl, nullptr, &restoredRaw);
            wil::unique_hlocal_ptr<void> restored(restoredRaw);
            SECURITY_DESCRIPTOR_CONTROL restoredControl{};
            DWORD restoredRevision             = 0u;
            const bool controlRead             = query == ERROR_SUCCESS && restored && restoredDacl &&
                                                 GetSecurityDescriptorControl(restored.get(), &restoredControl, &restoredRevision) != FALSE;
            const bool controlMatches          = controlRead && restoredControl == originalControl;
            const bool revisionMatches         = controlRead && restoredRevision == revision;
            const bool sizeMatches             = controlRead && restoredDacl->AclSize == originalDacl->AclSize;
            const bool bytesMatch              = sizeMatches && std::memcmp(restoredDacl, originalDacl, originalDacl->AclSize) == 0;
            const DWORD originalDescriptorSize = GetSecurityDescriptorLength(originalSecurity.get());
            const DWORD restoredDescriptorSize = controlRead && IsValidSecurityDescriptor(restored.get()) ? GetSecurityDescriptorLength(restored.get()) : 0u;
            const bool descriptorSizeMatches   = restoredDescriptorSize == originalDescriptorSize && restoredDescriptorSize != 0u;
            const bool descriptorBytesMatch    = descriptorSizeMatches && std::memcmp(restored.get(), originalSecurity.get(), originalDescriptorSize) == 0;
            if (! controlRead || ! controlMatches || ! revisionMatches || ! sizeMatches || ! bytesMatch || ! descriptorSizeMatches || ! descriptorBytesMatch)
            {
                AppendLog(std::format(L"Pinned tree ACL restore: readback mismatch (query={} controlRead={} control={} revision={} size={} bytes={} "
                                      L"descriptorSize={} descriptorBytes={} originalControl={} restoredControl={} originalSize={} restoredSize={}).",
                                      query,
                                      controlRead,
                                      controlMatches,
                                      revisionMatches,
                                      sizeMatches,
                                      bytesMatch,
                                      descriptorSizeMatches,
                                      descriptorBytesMatch,
                                      originalControl,
                                      restoredControl,
                                      originalDacl->AclSize,
                                      controlRead ? restoredDacl->AclSize : 0u));
                return false;
            }
            securityChanged = false;
            return true;
        };
        const auto restoreGuard = wil::scope_exit([&]() noexcept
        {
            if (! CancelOutstandingSelfTestOperations(operations))
            {
                keepAclEvidence               = true;
                state.retainTempRootOnFailure = true;
                AppendLog(L"Pinned tree ACL cleanup could not reach the worker quiet point; case retained.");
                return;
            }
            if (! restoreAcl())
            {
                keepAclEvidence               = true;
                state.retainTempRootOnFailure = true;
                AppendLog(L"Pinned tree ACL cleanup failed to restore the original same-object DACL.");
            }
        });
        {
            wil::unique_handle deniedProbe(CreateFileW(file.c_str(),
                                                       FILE_WRITE_ATTRIBUTES,
                                                       FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                       nullptr,
                                                       OPEN_EXISTING,
                                                       FILE_FLAG_OPEN_REPARSE_POINT,
                                                       nullptr));
            const DWORD deniedError = deniedProbe ? ERROR_SUCCESS : GetLastError();
            if (deniedProbe || deniedError != ERROR_ACCESS_DENIED)
            {
                AppendLog(std::format(L"Pinned tree ACL denial probe unexpected (open={} error={}).", static_cast<bool>(deniedProbe), deniedError));
                return reject(L"ACL fixture did not deny attribute-write access");
            }
        }
        const auto deletion = scope.StartDelete({location / tree.filename()}, false);
        if (! deletion.has_value())
            return reject(L"ACL Delete was not admitted");
        const auto card = scope.WaitForQuestion(deletion.value(), L"ACL Delete card");
        if (! card.has_value() || ! IsByNameCard(card.value()) || ! scope.Answer(deletion.value(), card.value(), IdentityLessAction::PermanentDelete))
            return reject(L"ACL Delete did not reach its by-name consent");
        const CompletedTaskInfo* end = scope.CancelQuestionsUntilEnd(deletion.value(), L"ACL Delete completion");
        if (end == nullptr)
        {
            keepAclEvidence = true;
            return reject(L"ACL Delete did not reach its worker quiet point");
        }
        std::error_code existenceError;
        const bool exists  = std::filesystem::exists(file, existenceError);
        const auto receipt = TakeFileOpsItemReceiptForSelfTest(deletion.value(), 0u);
        const size_t accessDenials =
            readonly ? CountLiveIdentityLessDiagnostics(operations, deletion.value(), L"delete.permanent.byName", HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED)) : 0u;
        const bool expected = ! existenceError && end != nullptr &&
                              (readonly ? FAILED(end->hr) && exists && IsKeptReceipt(receipt) && accessDenials != 0u : SUCCEEDED(end->hr) && ! exists);
        if (! restoreAcl())
            return reject(L"ACL fixture could not restore and verify its original same-object DACL");
        if (! expected)
            return reject(std::format(L"ACL Delete unexpected result: readonly={} completed={} hr=0x{:08X} exists={} accessDenials={}",
                                      readonly,
                                      end != nullptr,
                                      end ? static_cast<unsigned long>(end->hr) : 0ul,
                                      exists,
                                      accessDenials));
        aclVariantSucceeded = true;
    }
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeChangedEntry", L"changed;missing;readonly-changed", 0u, 3u, 0u, S_OK);
    return true;
}

// I35 S4 round 3: a refused Recycle escalated to a delete by name stops on a file written into the folder after
// its last listing: the listed files are deleted, the folder and the new file are kept, and the stop is reported
// as a partial delete (an Error naming N of M listed items) with the committed, original-present receipt.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeEscalationPartialChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, escalation partial: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-escalation-partial";
    if (! RecreateEmptyDirectory(root / L"old" / L"Sub"))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    const std::filesystem::path shared   = root / L"old";
    const std::filesystem::path late     = shared / L"Sub" / L"late.bin";
    if (! WriteFilledTestFile(shared / L"a.bin", 2048u, 0xB1u) || ! WriteFilledTestFile(shared / L"Sub" / L"b.bin", 1024u, 0xB2u))
        return reject(L"fixtures unavailable");
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location) ||
        SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), (location / L"old").c_str()) == FALSE || ! ArmIdentityLessByNamePause(location / L"old"))
        return reject(L"the identity-less, Recycle-failure or pause injection could not be configured");

    const auto recycle = scope.StartDelete({location / L"old"}, true);
    if (! recycle.has_value())
        return reject(L"the Recycle was not admitted");
    const auto escalation = scope.WaitForQuestion(recycle.value(), L"escalation partial question");
    if (! escalation.has_value() || ! IsByNameEscalation(escalation.value(), false) ||
        ! scope.Answer(recycle.value(), escalation.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the refused Recycle did not ask its delete by name: {}", DescribeIdentityLessPrompt(escalation)));
    const bool paused  = WaitIdentityLessByNamePause(state, recycle.value(), L"escalation partial pause");
    const bool wroteIt = paused && WriteFilledTestFile(late, 777u, 0xB3u);
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessByNamePauseReleaseEnv.data(), L"1"));
    if (! paused || ! wroteIt)
        return reject(std::format(L"the escalated delete never paused between its listing and its deletions (paused={} wrote={})", paused, wroteIt));

    const CompletedTaskInfo* end = scope.CancelQuestionsUntilEnd(recycle.value(), L"escalation partial end");
    const auto receipt           = TakeFileOpsItemReceiptForSelfTest(recycle.value(), 0u);
    std::vector<IdentityLessDiagnostic> entries;
    operations->CollectDiagnostics(entries);
    const size_t partialNotes   = static_cast<size_t>(std::ranges::count_if(entries,
                                                                            [&](const IdentityLessDiagnostic& entry) noexcept
    {
        return entry.taskId == recycle.value() && entry.category == L"delete.recycle.byName" && entry.severity == IdentityLessSeverity::Error &&
               entry.message.find(L"deleting 2 of the 3 items") != std::wstring::npos;
    }));
    const bool lateKept         = FileSizeEquals(late, 777u);
    const bool listedRemoved    = ! std::filesystem::exists(shared / L"a.bin") && ! std::filesystem::exists(shared / L"Sub" / L"b.bin");
    const bool foldersKept      = std::filesystem::is_directory(shared / L"Sub");
    const std::wstring observed = std::format(L"hr=0x{:08X} lateKept={} listedRemoved={} foldersKept={} partialNotes={} receipt=[{}]",
                                              end != nullptr ? static_cast<unsigned long>(end->hr) : 0ul,
                                              lateKept,
                                              listedRemoved,
                                              foldersKept,
                                              partialNotes,
                                              DescribeItemReceipt(receipt));
    AppendLog(std::format(L"Pinned tree, escalation partial: {}", observed));
    if (end == nullptr || SUCCEEDED(end->hr) || ! lateKept || ! listedRemoved || ! foldersKept || partialNotes == 0u || ! IsPartialTreeReceipt(receipt))
        return reject(std::format(L"the escalated delete did not report its partial delete: {}", observed));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeEscalationPartial", L"late-file-kept;partial", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 3 (hardening): a listed folder swapped for a junction after the delete's last listing never
// redirects the delete, even with a listing that reports no file index (the per-entry facts are then the only
// check): the file the junction leads to, forged with the listed file's name, size, times and attributes,
// survives. Local spelling: NTFS follows the junction for any open below it.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeLinkSwapChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, link swap: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path root    = state.tempRoot / L"identity-less-link-swap";
    const std::filesystem::path tree    = root / L"old";
    const std::filesystem::path sub     = tree / L"Sub";
    const std::filesystem::path listed  = sub / L"b.bin";
    const std::filesystem::path outside = root / L"outside";
    const std::filesystem::path decoy   = outside / L"b.bin";
    const std::filesystem::path parked  = root / L"parked";
    if (! RecreateEmptyDirectory(sub) || ! RecreateEmptyDirectory(outside) || ! RecreateEmptyDirectory(parked) || ! WriteFilledTestFile(listed, 1024u, 0xC1u) ||
        ! WriteFilledTestFile(decoy, 1024u, 0xC2u))
        return reject(L"case root unavailable");
    const auto removeRoot = wil::scope_exit([&]() noexcept
    {
        static_cast<void>(RemoveDirectoryW(sub.c_str())); // the junction, never its target
        static_cast<void>(SelfTest::RemoveAll(root));
    });
    // The decoy carries the listed file's times, so only an identity could tell the two apart.
    {
        wil::unique_hfile source(
            CreateFileW(listed.c_str(), FILE_READ_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, 0, nullptr));
        wil::unique_hfile target(
            CreateFileW(decoy.c_str(), FILE_WRITE_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, 0, nullptr));
        FILETIME creation{};
        FILETIME access{};
        FILETIME write{};
        if (! source || ! target || GetFileTime(source.get(), &creation, &access, &write) == FALSE ||
            SetFileTime(target.get(), &creation, &access, &write) == FALSE)
            return reject(L"the decoy could not take the listed file's times");
    }
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(root) || SetEnvironmentVariableW(kIdentityLessByNameListWithoutIndexEnv.data(), L"1") == FALSE ||
        ! ArmIdentityLessByNamePause(tree))
        return reject(L"the identity-less, index-less listing or pause injection could not be configured");

    const auto deletion = scope.StartDelete({tree}, false);
    if (! deletion.has_value())
        return reject(L"the delete by name was not admitted");
    const auto card = scope.WaitForQuestion(deletion.value(), L"link swap card");
    if (! card.has_value() || ! IsByNameCard(card.value()) || ! scope.Answer(deletion.value(), card.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the delete by name did not ask its card: {}", DescribeIdentityLessPrompt(card)));
    const bool paused  = WaitIdentityLessByNamePause(state, deletion.value(), L"link swap pause");
    const bool swapped = paused && MoveFileExW(sub.c_str(), (parked / L"Sub").c_str(), 0) != FALSE && TryCreateJunction(sub, outside);
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessByNamePauseReleaseEnv.data(), L"1"));
    if (! paused || ! swapped)
        return reject(std::format(L"the listed folder could not be swapped for a junction at the pause (paused={} swapped={})", paused, swapped));

    const CompletedTaskInfo* deleteEnd = scope.CancelQuestionsUntilEnd(deletion.value(), L"link swap delete");
    const bool decoyKept               = FileSizeEquals(decoy, 1024u);
    const bool originalKept            = FileSizeEquals(parked / L"Sub" / L"b.bin", 1024u);
    const std::wstring observed        = std::format(
        L"deleteHr=0x{:08X} decoyKept={} originalKept={}", deleteEnd != nullptr ? static_cast<unsigned long>(deleteEnd->hr) : 0ul, decoyKept, originalKept);
    AppendLog(std::format(L"Pinned tree, link swap: {}", observed));
    if (deleteEnd == nullptr || SUCCEEDED(deleteEnd->hr) || ! decoyKept || ! originalKept)
        return reject(std::format(L"a junction swapped in after the listing redirected the delete: {}", observed));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeLinkSwap", L"junction-refused", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 3: a sub-folder the location refuses to open with ERROR_NOT_SUPPORTED while the folder is listed
// for a delete by name is an open failure (ERROR_OPEN_FAILED, refused at Preparing, nothing deleted), never the
// identity-delete contract's "the location can identify this object".
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeSubfolderOpenChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, sub-folder open: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-subfolder-open";
    if (! RecreateEmptyDirectory(root / L"old" / L"Sub") || ! WriteFilledTestFile(root / L"old" / L"a.bin", 512u, 0xD1u) ||
        ! WriteFilledTestFile(root / L"old" / L"Sub" / L"b.bin", 512u, 0xD2u))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location) ||
        SetEnvironmentVariableW(kIdentityLessBindOpenNotSupportedEnv.data(), (location / L"old" / L"Sub").c_str()) == FALSE)
        return reject(L"the identity-less or open-refusal injection could not be configured");

    const auto deletion = scope.StartDelete({location / L"old"}, false);
    if (! deletion.has_value())
        return reject(L"the Delete was not admitted");
    const auto question = scope.WaitForQuestion(deletion.value(), L"sub-folder open refusal");
    if (question.has_value())
    {
        static_cast<void>(scope.CancelQuestionsUntilEnd(deletion.value(), L"sub-folder open refusal question"));
        return reject(std::format(L"a folder whose sub-folder could not be opened was offered a delete by name: {}", DescribeIdentityLessPrompt(question)));
    }
    const CompletedTaskInfo* end = scope.WaitForEnd(deletion.value(), L"sub-folder open refusal");
    const auto summary           = FindIdentityLessSummary(operations, deletion.value());
    const bool reasoned          = summary.has_value() && std::ranges::any_of(summary->issueDiagnostics, [](const IdentityLessDiagnostic& issue) noexcept {
        return issue.category == L"preparation.deleteRoot.byName" && issue.status == HRESULT_FROM_WIN32(ERROR_OPEN_FAILED);
    });
    const bool kept              = FileSizeEquals(root / L"old" / L"a.bin", 512u) && FileSizeEquals(root / L"old" / L"Sub" / L"b.bin", 512u);
    if (end == nullptr || end->hr != HRESULT_FROM_WIN32(ERROR_OPEN_FAILED) || ! reasoned || ! kept)
        return reject(
            std::format(L"a sub-folder refused with ERROR_NOT_SUPPORTED was not reported as an open failure: hr=0x{:08X} reasoned={} kept={} issues=[{}]",
                        end != nullptr ? static_cast<unsigned long>(end->hr) : 0ul,
                        reasoned,
                        kept,
                        summary.has_value() ? DescribeIdentityLessIssues(summary.value()) : std::wstring(L"<no summary>")));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeSubfolderOpen", L"open-failed", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 3: a Recycle of a folder over the by-name bounds keeps the reason its pin failed; once the Recycle
// is refused, the escalation asks nothing and says that the folder holds too many items to check by name.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeRecycleOverBudgetChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, Recycle over budget: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-recycle-budget";
    if (! RecreateEmptyDirectory(root / L"big"))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    for (unsigned int index = 0u; index < 4u; ++index)
    {
        if (! WriteFilledTestFile(root / L"big" / std::format(L"f{}.bin", index), 512u, static_cast<uint8_t>(0xE0u + index)))
            return reject(L"fixtures unavailable");
    }
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location) || SetEnvironmentVariableW(kIdentityLessByNameEntryBudgetEnv.data(), L"2") == FALSE ||
        SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), (location / L"big").c_str()) == FALSE)
        return reject(L"the identity-less, budget or Recycle-failure injection could not be configured");

    const auto recycle = scope.StartDelete({location / L"big"}, true);
    if (! recycle.has_value())
        return reject(L"the Recycle was not admitted");
    const auto question = scope.WaitForQuestion(recycle.value(), L"Recycle over budget");
    if (question.has_value())
    {
        static_cast<void>(scope.CancelQuestionsUntilEnd(recycle.value(), L"Recycle over budget question"));
        return reject(std::format(L"a Recycle over the by-name bounds asked a question: {}", DescribeIdentityLessPrompt(question)));
    }
    const CompletedTaskInfo* end = scope.WaitForEnd(recycle.value(), L"Recycle over budget");
    const auto summary           = FindIdentityLessSummary(operations, recycle.value());
    const bool reasoned          = summary.has_value() && std::ranges::any_of(summary->issueDiagnostics,
                                                                              [](const IdentityLessDiagnostic& issue) noexcept
    {
        return issue.category == L"delete.recycle.byName" && issue.status == HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_QUOTA) &&
               issue.userText.messageId == IDS_FILEOPS_NOTE_BY_NAME_TOO_MANY_ITEMS;
    });
    bool kept                    = true;
    for (unsigned int index = 0u; index < 4u; ++index)
        kept = kept && FileSizeEquals(root / L"big" / std::format(L"f{}.bin", index), 512u);
    if (end == nullptr || SUCCEEDED(end->hr) || ! reasoned || ! kept)
        return reject(std::format(L"the refused Recycle did not keep the reason of its pin: hr=0x{:08X} reasoned={} kept={} issues=[{}]",
                                  end != nullptr ? static_cast<unsigned long>(end->hr) : 0ul,
                                  reasoned,
                                  kept,
                                  summary.has_value() ? DescribeIdentityLessIssues(summary.value()) : std::wstring(L"<no summary>")));
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeRecycleOverBudget", L"reason-kept", 0u, 1u, 0u, S_OK);
    return true;
}

// I35 S4 round 3: another live task that holds the folder of a delete by name and will not wait for it (its
// overlap question decided, or running) refuses the delete with heldByAnotherTask, at the re-check after the
// card's answer and at the re-check right before the delete. The holder is a published registration that reads
// inside the folder.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeHolderChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, holders: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-holders";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");

    for (const bool atExecution : {false, true})
    {
        const std::wstring_view stage = atExecution ? L"execution" : L"recheck";
        if (! RecreateEmptyDirectory(root / stage) || ! WriteFilledTestFile(root / stage / L"x.bin", 2048u, 0xF1u))
            return reject(std::format(L"{}: fixture unavailable", stage));
        if (atExecution)
            SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(true);
        else
            SetFileOpsPermanentDeleteBeforeRecheckPauseForSelfTest(true);
        const auto deletion = scope.StartDelete({location / stage}, false);
        if (! deletion.has_value())
            return reject(std::format(L"{}: the delete by name was not admitted", stage));
        const auto card = scope.WaitForQuestion(deletion.value(), L"holder card");
        if (! card.has_value() || ! IsByNameCard(card.value()) || ! scope.Answer(deletion.value(), card.value(), IdentityLessAction::PermanentDelete))
            return reject(std::format(L"{}: the delete by name did not ask its card: {}", stage, DescribeIdentityLessPrompt(card)));
        const auto paused = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            return (atExecution ? HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest()
                                : HasFileOpsPermanentDeleteBeforeRecheckPauseEnteredForSelfTest()) ||
                   state.completedTasks.contains(deletion.value());
        },
            {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"holder pause"});

        // The holder reads x.bin inside the folder through the delete's own endpoint; its question decided
        // nothing about the delete (no Queue after), so it holds the path.
        std::unique_ptr<IdentityLessTask> holder;
        IdentityLessTask* const deleteTask = operations->FindTask(deletion.value());
        const auto deleteScopes            = deleteTask != nullptr ? deleteTask->LoadMutationInterlockScopes() : nullptr;
        if (paused.conditionMet && deleteScopes)
        {
            const auto byName = std::ranges::find_if(
                *deleteScopes, [](const FileOperations::MutationInterlockScope& candidate) noexcept { return candidate.byNameCorroborated; });
            if (byName != deleteScopes->end())
            {
                FileOperations::MutationInterlockScope reading = *byName;
                reading.access                                 = FileOperations::MutationInterlockAccess::ReadSource;
                reading.byNameCorroborated                     = false;
                reading.pinnedDeleteIdentity.reset();
                reading.providerPath = (std::filesystem::path(byName->providerPath) / L"x.bin").native();
                reading.providerPathKey.reset(); // The retargeted fixture deliberately exercises the exact keyless fallback.
                bool rebuiltReadingAnchors = reading.endpoint.pathIdentity.has_value();
                for (FileOperations::MutationInterlockAnchor& anchor : reading.anchors)
                {
                    rebuiltReadingAnchors =
                        rebuiltReadingAnchors && anchor.authority &&
                        TryGetFileSystemRelativePath(
                            reading.endpoint.pathIdentity.value(), anchor.authority->retained.providerPath, reading.providerPath, anchor.relativePath);
                    if (! rebuiltReadingAnchors)
                    {
                        break;
                    }
                    // Keep this fixture keyless on purpose while ensuring every retained authority
                    // still denotes an ancestor of the child path.
                    anchor.relativePathKey.reset();
                }
                if (rebuiltReadingAnchors)
                {
                    holder          = std::make_unique<IdentityLessTask>(*operations);
                    holder->_taskId = operations->AllocateLateQueueOrderKey();
                    holder->_admissionKey.store(holder->_taskId, std::memory_order_release);
                    holder->InstallPreparedMutationInterlockScopes({reading}, false);
                    operations->PublishPreparedMutationInterlock(*holder);
                    FolderWindow::FileOperationState::MutationInterlockRelations decided{};
                    decided.advisoryDecided = true;
                    operations->PublishMutationInterlockDecision(*holder, decided);
                }
            }
        }
        const uint64_t holderKey = holder ? holder->_admissionKey.load(std::memory_order_acquire) : 0u;
        if (atExecution)
        {
            ReleaseFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest();
            SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(false);
        }
        else
        {
            ReleaseFileOpsPermanentDeleteBeforeRecheckPauseForSelfTest();
            SetFileOpsPermanentDeleteBeforeRecheckPauseForSelfTest(false);
        }
        const CompletedTaskInfo* end = scope.CancelQuestionsUntilEnd(deletion.value(), L"holder delete");
        if (holderKey != 0u)
            operations->WithdrawPreparedMutationInterlock(holderKey);
        holder.reset();
        const size_t refused =
            CountLiveIdentityLessDiagnostics(operations, deletion.value(), L"delete.byName.heldByAnotherTask", HRESULT_FROM_WIN32(ERROR_BUSY));
        const bool kept = FileSizeEquals(root / stage / L"x.bin", 2048u);
        // Refused at Preparing the task ends ERROR_BUSY; refused at the delete, the item's question was answered Cancel.
        if (holderKey == 0u || end == nullptr || (atExecution ? SUCCEEDED(end->hr) : end->hr != HRESULT_FROM_WIN32(ERROR_BUSY)) || refused == 0u || ! kept)
            return reject(std::format(L"{}: a holder that will not wait for the delete did not refuse it: holder={} hr=0x{:08X} refused={} kept={}",
                                      stage,
                                      holderKey != 0u,
                                      end != nullptr ? static_cast<unsigned long>(end->hr) : 0ul,
                                      refused,
                                      kept));
    }
    Debug::Perf::Emit(L"FileOps.SelfTest.PinnedTreeHolders", L"recheck;execution", 0u, 2u, 0u, S_OK);
    return true;
}

// I35 S4 round 3 (M1): a delete by name of a tree of a few thousand entries, on the loopback alias, again there
// with a test-only budget of four held folders (each top folder held alone, its sub-folders in chunks of four),
// and, where path.smb.primary is configured, on a per-run child of the registered share. The log and the perf record keep
// the time from the start to the card (the pin listing) and from the answer to the end (the re-check listing,
// the execution listing and the deletions); the case asserts only that the whole tree is deleted.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeScaleChecksImpl(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Pinned tree, scale: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    constexpr unsigned int kTopFolders     = 6u;
    constexpr unsigned int kSubFolders     = 10u;
    constexpr unsigned int kFilesPerFolder = 40u;
    constexpr uint64_t kEntries            = kTopFolders + kTopFolders * kSubFolders + kTopFolders * kSubFolders * kFilesPerFolder;
    const auto buildTree                   = [&](const std::filesystem::path& tree) noexcept
    {
        if (! RecreateEmptyDirectory(tree))
            return false;
        for (unsigned int top = 0u; top < kTopFolders; ++top)
        {
            for (unsigned int sub = 0u; sub < kSubFolders; ++sub)
            {
                const std::filesystem::path folderPath = tree / std::format(L"t{}", top) / std::format(L"s{}", sub);
                if (! RecreateEmptyDirectory(folderPath))
                    return false;
                for (unsigned int file = 0u; file < kFilesPerFolder; ++file)
                {
                    if (! WriteFilledTestFile(folderPath / std::format(L"f{}.bin", file), 64u, static_cast<uint8_t>(file)))
                        return false;
                }
            }
        }
        return true;
    };
    bool deadlineWitnessesChecked = false;
    const auto measure            = [&](std::wstring_view where, const std::filesystem::path& tree, const std::filesystem::path& providerTree) noexcept -> bool
    {
        IdentityLessCaseScope scope(state, operations);
        if (! deadlineWitnessesChecked)
        {
            // Zero is not an allocated task. Exercise exhaustion without starting or mutating a real operation.
            constexpr uint64_t absentTask = 0u;
            if (operations->FindTask(absentTask) != nullptr || state.completedTasks.contains(absentTask))
                return reject(L"deadline witness task is not absent");
            const auto defaultBudget = IdentityLessCaseScope::WaitBudget(std::nullopt);
            if (! defaultBudget.has_value() || defaultBudget.value() != SelfTest::Scale(kIdentityLessWait))
                return reject(L"default completion wait changed");
            const IdentityLessCaseScope::CompletionDeadline expired = std::chrono::steady_clock::now() - std::chrono::milliseconds{1};
            const auto expiredStarted                               = std::chrono::steady_clock::now();
            if (scope.WaitForQuestion(absentTask, L"expired scale question", expired).has_value() ||
                scope.WaitForEnd(absentTask, L"expired scale completion", expired) != nullptr ||
                scope.CancelQuestionsUntilEnd(absentTask, L"expired scale questions", nullptr, expired) != nullptr ||
                std::chrono::steady_clock::now() - expiredStarted >= SelfTest::Scale(std::chrono::seconds{1}))
                return reject(L"an exhausted completion deadline started another wait");
            const auto sharedStarted                               = std::chrono::steady_clock::now();
            const IdentityLessCaseScope::CompletionDeadline shared = sharedStarted + SelfTest::Scale(std::chrono::milliseconds{15});
            if (scope.WaitForQuestion(absentTask, L"shared scale question", shared).has_value() ||
                scope.WaitForEnd(absentTask, L"shared scale completion", shared) != nullptr ||
                scope.CancelQuestionsUntilEnd(absentTask, L"shared scale questions", nullptr, shared) != nullptr ||
                IdentityLessCaseScope::WaitBudget(shared).has_value() ||
                std::chrono::steady_clock::now() - sharedStarted >= SelfTest::Scale(std::chrono::seconds{1}))
                return reject(L"successive completion waits renewed their shared deadline");
            AppendLog(L"Pinned tree, scale: default wait, immediate expiry and shared deadline witnesses passed.");
            deadlineWitnessesChecked = true;
        }
        const auto started  = std::chrono::steady_clock::now();
        const auto deletion = scope.StartDelete({providerTree}, false);
        if (! deletion.has_value())
            return reject(std::format(L"{}: the delete by name was not admitted", where));
        const auto card     = scope.WaitForQuestion(deletion.value(), L"scale card");
        const auto answered = std::chrono::steady_clock::now();
        if (! card.has_value() || ! IsByNameCard(card.value()) || ! scope.Answer(deletion.value(), card.value(), IdentityLessAction::PermanentDelete))
            return reject(std::format(L"{}: the delete by name did not ask its card: {}", where, DescribeIdentityLessPrompt(card)));
        // Only the configured NAS scale scenario gets one scaled post-consent budget.
        const IdentityLessCaseScope::CompletionDeadline deadline =
            where == L"nas" ? IdentityLessCaseScope::CompletionDeadline{std::chrono::steady_clock::now() + SelfTest::Scale(std::chrono::seconds{180})}
                            : std::nullopt;
        const CompletedTaskInfo* end = scope.CancelQuestionsUntilEnd(deletion.value(), L"scale delete", nullptr, deadline);
        const auto ended             = std::chrono::steady_clock::now();
        const auto cardMs            = std::chrono::duration_cast<std::chrono::milliseconds>(answered - started).count();
        const auto runMs             = std::chrono::duration_cast<std::chrono::milliseconds>(ended - answered).count();
        const bool deleted           = ! std::filesystem::exists(tree);
        const HRESULT completionHr   = end != nullptr ? end->hr : E_PENDING;
        const HRESULT scenarioHr =
            end == nullptr ? HRESULT_FROM_WIN32(ERROR_TIMEOUT) : (end->hr == S_OK && deleted ? S_OK : (FAILED(end->hr) ? end->hr : E_FAIL));
        AppendLog(std::format(L"Pinned tree, scale ({}): entries={} card={} ms run={} ms completionAvailable={} completionHr=0x{:08X} "
                              L"scenarioHr=0x{:08X} deleted={}",
                              where,
                              kEntries,
                              cardMs,
                              runMs,
                              end != nullptr,
                              static_cast<unsigned long>(completionHr),
                              static_cast<unsigned long>(scenarioHr),
                              deleted));
        if (end == nullptr)
        {
            // Owner-thread delivery and atomic task observations are independent witnesses,
            // not a coherent snapshot. Never read the worker result before its release flag.
            const auto* current = operations->FindTask(deletion.value());
            const bool finished = current && current->_taskFinished.load(std::memory_order_acquire);
            const bool active   = operations->DebugAreBothAdmissionsActiveForSelfTest(deletion.value(), deletion.value());
            AppendLog(std::format(L"Pinned tree, scale WAIT FAILURE {} task={} taskPresent={} finished={} workerHr=0x{:08X} "
                                  L"lifecycle={} started={} reserved={} entered={} waiting={} waitingOthers={} "
                                  L"readinessComplete={} readinessHr=0x{:08X} activeAdmission={}",
                                  where,
                                  deletion.value(),
                                  current != nullptr,
                                  finished,
                                  static_cast<unsigned long>(finished ? current->GetResult() : E_PENDING),
                                  current ? static_cast<unsigned int>(current->GetLifecyclePhase()) : 0u,
                                  current && current->HasStarted(),
                                  current && current->HasReservedOperation(),
                                  current && current->HasEnteredOperation(),
                                  current && current->IsWaitingInQueue(),
                                  current && current->IsWaitingForOthers(),
                                  current && current->_selectedRootReadinessComplete.load(std::memory_order_acquire),
                                  static_cast<unsigned long>(current ? current->_selectedRootReadinessStatus.load(std::memory_order_acquire) : E_PENDING),
                                  active));
        }
        Debug::Perf::EmitDurationUs(
            L"FileOps.SelfTest.PinnedTreeScale", where, static_cast<uint64_t>(runMs) * 1000u, kEntries, static_cast<uint64_t>(cardMs), scenarioHr);
        if (end == nullptr || end->hr != S_OK || ! deleted)
            return reject(std::format(L"{}: the tree was not deleted by name (completionAvailable={} completionHr=0x{:08X} "
                                      L"scenarioHr=0x{:08X} deleted={})",
                                      where,
                                      end != nullptr,
                                      static_cast<unsigned long>(completionHr),
                                      static_cast<unsigned long>(scenarioHr),
                                      deleted));
        return true;
    };

    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");
    const std::filesystem::path root = state.tempRoot / L"identity-less-scale";
    const auto removeRoot            = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    if (! buildTree(root / L"tree"))
        return reject(L"local tree unavailable");
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    if (! IdentityLessCaseScope::MakeIdentityLess(location) ||
        ! measure(uncStatus == LoopbackShareStatus::Reachable ? L"loopback" : L"local", root / L"tree", location / L"tree"))
        return false;
    // The same tree with a hold budget of 4 folders: no top folder's subtree (11 folders) fits, so each is held
    // alone and its sub-folders go in chunks of four (the case scope clears the budget and the location).
    if (! buildTree(root / L"tree") || ! IdentityLessCaseScope::MakeIdentityLess(location) ||
        SetEnvironmentVariableW(kIdentityLessByNameHoldBudgetEnv.data(), L"4") == FALSE)
        return reject(L"local tree for the chunked delete unavailable");
    if (! measure(L"chunks", root / L"tree", location / L"tree"))
        return false;
    static_cast<void>(SetEnvironmentVariableW(kSelfTestEnvBindIdentityUnsupportedPath.data(), nullptr));

    // The registered NAS share (path.smb.primary) is identity-less by itself.
    const std::wstring smbRootText = GetEnvVarTrimmed(L"REDSALAMANDER_SELFTEST_SMB_ROOT");
    if (smbRootText.empty())
    {
        AppendLog(L"Pinned tree, scale: the NAS part is skipped (path.smb.primary is not configured).");
        return true;
    }
    const std::filesystem::path child = std::filesystem::path(smbRootText) /
                                        std::format(L"identity-less-scale-{}-{:X}", GetCurrentProcessId(), static_cast<unsigned long long>(GetTickCount64()));
    const auto removeChild            = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(child)); });
    if (! buildTree(child / L"tree"))
        return reject(std::format(L"NAS tree under '{}' unavailable", child.native()));
    return measure(L"nas", child / L"tree", child / L"tree");
}

// Own the live Local instance's temporary setting through the final worker quiet point, without
// changing the user's persisted plugin configuration. Success includes a verified restoration.
[[nodiscard]] bool RunDeleteIdentityLessPinnedTreeScaleChecks(SelfTestState& state) noexcept
{
    auto* operations = TryGetFileOps(TryGetFolderWindow(state.mainWindow));
    if (! operations || ! state.fsLocal || ! state.infoLocal || ! CancelOutstandingSelfTestOperations(operations))
        return false;
    // This local transaction is specific to the live selftest provider and its
    // host settings mirror. The common setter owns mutation and dirty tracking.
    std::function<bool(const std::function<bool()>&)> withTemporaryBudget;
    withTemporaryBudget = [&](const std::function<bool()>& body) noexcept -> bool
    {
        std::string original;
        if (! BackupPluginConfiguration(state.infoLocal.get(), original))
            return false;
        const auto originalRoute = FileSystemRouteContract::Query(state.fsLocal.get(), L"/", FILESYSTEM_DELETE, kPluginIdLocal);
        if (originalRoute.state != FileSystemRouteContract::QueryState::Available)
            return false;
        const uint32_t originalBudget = originalRoute.snapshot.deleteMaxConcurrency;
        const bool originalDirty      = state.localConfigDirty;
        const std::wstring pluginId(kPluginIdLocal);
        const auto entry = g_settings.plugins.configurationByPluginId.find(pluginId);
        std::optional<Common::Settings::JsonValue> originalHost;
        if (entry != g_settings.plugins.configurationByPluginId.end())
            originalHost = entry->second;
        bool restored       = false;
        bool canonicalReady = false;
        std::string canonical;
        const auto restore = [&]() noexcept
        {
            if (restored)
                return true;
            state.localConfigDirty = true;
            if (! CancelOutstandingSelfTestOperations(operations))
            {
                AppendLog(L"Pinned tree, scale: Local configuration restoration failed to reach worker quiet.");
                return false;
            }
            const bool set = SetPluginConfiguration(state.infoLocal.get(), canonicalReady ? canonical : original);
            if (! set)
            {
                AppendLog(std::format(L"Pinned tree, scale: Local configuration restoration setter failed: canonicalReady={}.", canonicalReady));
                return false;
            }
            std::string actual;
            const auto route  = FileSystemRouteContract::Query(state.fsLocal.get(), L"/", FILESYSTEM_DELETE, kPluginIdLocal);
            const bool read   = BackupPluginConfiguration(state.infoLocal.get(), actual);
            const bool same   = canonicalReady && read && actual == canonical;
            const bool budget = route.state == FileSystemRouteContract::QueryState::Available && route.snapshot.deleteMaxConcurrency == originalBudget;
            if (! canonicalReady || ! same || ! budget)
            {
                AppendLog(std::format(L"Pinned tree, scale: Local restore verification failed: canonicalReady={} read={} same={} actualLength={} "
                                      L"expectedLength={} budget={}",
                                      canonicalReady,
                                      read,
                                      same,
                                      actual.size(),
                                      canonical.size(),
                                      budget));
                return false;
            }
            if (originalHost.has_value())
                g_settings.plugins.configurationByPluginId[pluginId] = originalHost.value();
            else
                g_settings.plugins.configurationByPluginId.erase(pluginId);
            state.localConfigDirty = originalDirty;
            restored               = true;
            return true;
        };
        const auto restoreOnExit = wil::scope_exit([&]() noexcept { static_cast<void>(restore()); });
        // A fresh getter may return {}, whereas the setter adds canonical policy.
        // Keep the guard active across this first mutation as well.
        if (! SetPluginConfiguration(state.infoLocal.get(), original) || ! BackupPluginConfiguration(state.infoLocal.get(), canonical))
            return false;
        canonicalReady             = true;
        const auto normalizedRoute = FileSystemRouteContract::Query(state.fsLocal.get(), L"/", FILESYSTEM_DELETE, kPluginIdLocal);
        if (normalizedRoute.state != FileSystemRouteContract::QueryState::Available || normalizedRoute.snapshot.deleteMaxConcurrency != originalBudget)
            return false;
        if (! SetPluginConfiguration(state.infoLocal.get(), R"json({"concurrencyMode":"manual","deleteMaxConcurrency":8})json"))
            return false;
        const auto requestedRoute = FileSystemRouteContract::Query(state.fsLocal.get(), L"/", FILESYSTEM_DELETE, kPluginIdLocal);
        AppendLog(std::format(L"Pinned tree, scale: Local Delete budget original={} requested=8 effective={}",
                              originalBudget,
                              requestedRoute.state == FileSystemRouteContract::QueryState::Available ? requestedRoute.snapshot.deleteMaxConcurrency : 0u));
        if (requestedRoute.state != FileSystemRouteContract::QueryState::Available || requestedRoute.snapshot.deleteMaxConcurrency != 8u)
            return false;
        if (! body())
            return false;
        return restore();
    };
    // The outer transaction protects the caller while the inner transactions
    // exercise both map lineages without requiring the optional NAS fixture.
    return withTemporaryBudget([&]() noexcept
    {
        const std::wstring pluginId(kPluginIdLocal);
        // The setter canonicalizes {}; this checks its normalized default semantics.
        if (! SetPluginConfiguration(state.infoLocal.get(), "{}"))
            return false;
        g_settings.plugins.configurationByPluginId.erase(pluginId);
        state.localConfigDirty     = false;
        const bool defaultRestored = withTemporaryBudget([]() noexcept { return true; });
        if (! defaultRestored || state.localConfigDirty || g_settings.plugins.configurationByPluginId.contains(pluginId))
            return false;
        if (! SetPluginConfiguration(state.infoLocal.get(), R"json({"concurrencyMode":"manual","deleteMaxConcurrency":2})json"))
            return false;
        state.localConfigDirty = true;
        const auto savedHost   = g_settings.plugins.configurationByPluginId.at(pluginId);
        std::string savedProvider;
        if (! BackupPluginConfiguration(state.infoLocal.get(), savedProvider))
            return false;
        // A failed body takes the same scope-guard path as an early fixture exit.
        if (withTemporaryBudget([]() noexcept { return false; }) || ! state.localConfigDirty ||
            ! g_settings.plugins.configurationByPluginId.contains(pluginId) || g_settings.plugins.configurationByPluginId.at(pluginId).value != savedHost.value)
            return false;
        std::string afterProvider;
        const auto afterRoute = FileSystemRouteContract::Query(state.fsLocal.get(), L"/", FILESYSTEM_DELETE, kPluginIdLocal);
        if (! BackupPluginConfiguration(state.infoLocal.get(), afterProvider) || afterProvider != savedProvider ||
            afterRoute.state != FileSystemRouteContract::QueryState::Available || afterRoute.snapshot.deleteMaxConcurrency != 2u)
            return false;
        AppendLog(L"Pinned tree, scale: normalized default, nondefault and early-exit configuration restoration witnesses passed.");
        if (! SetPluginConfiguration(state.infoLocal.get(), R"json({"concurrencyMode":"manual","deleteMaxConcurrency":8})json"))
            return false;
        return RunDeleteIdentityLessPinnedTreeScaleChecksImpl(state);
    });
}

// I35 S4 (red-team HIGH c and b, round 2): a folder deleted by name carries its last-write time in its
// facts, so a child added after the pin, while the card waits or between the answer and the delete,
// refuses with ERROR_REVISION_MISMATCH and deletes nothing. A task admitted after the answer, before the
// re-check or while the delete is about to run, sees the published delete: it is asked about it, cannot
// run at the same time, and its pending question does not refuse the delete.
[[nodiscard]] bool RunDeleteIdentityLessFolderChangeAndHolderChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Identity-less folder change and holders: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-folder-holders";
    if (! RecreateEmptyDirectory(root / L"share") || ! RecreateEmptyDirectory(root / L"copy-out"))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path share    = root / L"share";
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(share) : share;
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");
    const std::wstring heldCategory = L"delete.byName.heldByAnotherTask";

    // 1. A child added while the card waits: the re-check after the answer refuses, nothing deleted.
    const std::filesystem::path cardFolder = share / L"child-on-card";
    if (! RecreateEmptyDirectory(cardFolder) || ! WriteFilledTestFile(cardFolder / L"a.bin", 2048u, 0x51u))
        return reject(L"card-time fixture unavailable");
    const auto cardTask = scope.StartDelete({location / cardFolder.filename()}, false);
    if (! cardTask.has_value())
        return reject(L"the card-time Delete was not admitted");
    const auto cardQuestion = scope.WaitForQuestion(cardTask.value(), L"card-time child card");
    if (! cardQuestion.has_value() || ! IsByNameCard(cardQuestion.value()) || ! WriteFilledTestFile(cardFolder / L"added.bin", 1024u, 0x52u) ||
        ! scope.Answer(cardTask.value(), cardQuestion.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the card-time folder could not be changed while its card waited: {}", DescribeIdentityLessPrompt(cardQuestion)));
    const CompletedTaskInfo* cardEnd = scope.WaitForEnd(cardTask.value(), L"card-time child Delete");
    const auto cardSummary           = FindIdentityLessSummary(operations, cardTask.value());
    if (cardEnd == nullptr || cardEnd->hr != HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) || ! FileSizeEquals(cardFolder / L"a.bin", 2048u) ||
        ! FileSizeEquals(cardFolder / L"added.bin", 1024u) || ! cardSummary.has_value() ||
        CountIdentityLessIssues(
            cardSummary.value(), L"delete.confirmation.identityChanged", IdentityLessSeverity::Error, HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH)) != 1u)
        return reject(std::format(L"a child added while the card waited was not refused: hr=0x{:08X} a={} added={} issues=[{}]",
                                  cardEnd != nullptr ? static_cast<unsigned long>(cardEnd->hr) : 0ul,
                                  std::filesystem::exists(cardFolder / L"a.bin"),
                                  std::filesystem::exists(cardFolder / L"added.bin"),
                                  cardSummary.has_value() ? DescribeIdentityLessIssues(cardSummary.value()) : std::wstring(L"<no summary>")));

    // 2. A child added between the answer and the delete: the deleting handle refuses before the walk.
    const std::filesystem::path lateFolder = share / L"child-before-delete";
    if (! RecreateEmptyDirectory(lateFolder) || ! WriteFilledTestFile(lateFolder / L"a.bin", 2048u, 0x53u))
        return reject(L"delete-time fixture unavailable");
    SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(true);
    const auto lateTask = scope.StartDelete({location / lateFolder.filename()}, false);
    if (! lateTask.has_value())
        return reject(L"the delete-time Delete was not admitted");
    const auto lateCard = scope.WaitForQuestion(lateTask.value(), L"delete-time child card");
    if (! lateCard.has_value() || ! IsByNameCard(lateCard.value()) || ! scope.Answer(lateTask.value(), lateCard.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the delete-time card could not be answered: {}", DescribeIdentityLessPrompt(lateCard)));
    const auto latePaused    = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest() || state.completedTasks.contains(lateTask.value());
    }, {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"delete-time child pause"});
    const bool addedInWindow = latePaused.conditionMet && HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest() &&
                               WriteFilledTestFile(lateFolder / L"added.bin", 1024u, 0x54u);
    ReleaseFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest();
    SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(false);
    if (! addedInWindow)
        return reject(L"a child could not be added between the answer and the delete");
    std::vector<IdentityLessPrompt> lateQuestions;
    const CompletedTaskInfo* lateEnd = scope.CancelQuestionsUntilEnd(lateTask.value(), L"delete-time child Delete", &lateQuestions);
    const std::wstring mismatchText =
        std::format(L"openHr=0x00000000 identityHr=0x{:08X}", static_cast<unsigned long>(HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH)));
    const size_t lateRefusals =
        CountLiveIdentityLessDiagnostics(operations, lateTask.value(), L"delete.permanent.byName", HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH), mismatchText);
    const bool lateQuestionsSafe = std::ranges::none_of(
        lateQuestions, [](const IdentityLessPrompt& prompt) noexcept { return PromptHasAction(prompt, IdentityLessAction::PermanentDelete); });
    if (lateEnd == nullptr || SUCCEEDED(lateEnd->hr) || lateRefusals != 1u || ! lateQuestionsSafe || ! FileSizeEquals(lateFolder / L"a.bin", 2048u) ||
        ! FileSizeEquals(lateFolder / L"added.bin", 1024u))
        return reject(std::format(L"a child added between the answer and the delete was not refused on the deleting handle: hr=0x{:08X} "
                                  L"refusals={} questions={} a={} added={}",
                                  lateEnd != nullptr ? static_cast<unsigned long>(lateEnd->hr) : 0ul,
                                  lateRefusals,
                                  lateQuestions.size(),
                                  std::filesystem::exists(lateFolder / L"a.bin"),
                                  std::filesystem::exists(lateFolder / L"added.bin")));

    // 3. A task admitted between the answer and its re-check (a Recycle of a child): the delete is already
    //    published, so the Recycle is asked about it (by-name problem, no Run at the same time) and cannot
    //    touch the folder first; its pending question does not refuse the delete, which removes the folder.
    const std::filesystem::path recheckFolder = share / L"held-after-answer";
    if (! RecreateEmptyDirectory(recheckFolder) || ! WriteFilledTestFile(recheckFolder / L"x.bin", 2048u, 0x55u) ||
        SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), (location / recheckFolder.filename() / L"x.bin").c_str()) == FALSE)
        return reject(L"re-check fixture unavailable");
    SetFileOpsPermanentDeleteBeforeRecheckPauseForSelfTest(true);
    const auto recheckTask = scope.StartDelete({location / recheckFolder.filename()}, false);
    if (! recheckTask.has_value())
        return reject(L"the re-check Delete was not admitted");
    const auto recheckCard = scope.WaitForQuestion(recheckTask.value(), L"re-check card");
    if (! recheckCard.has_value() || ! IsByNameCard(recheckCard.value()) ||
        ! scope.Answer(recheckTask.value(), recheckCard.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the re-check card could not be answered: {}", DescribeIdentityLessPrompt(recheckCard)));
    const auto recheckPaused = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return HasFileOpsPermanentDeleteBeforeRecheckPauseEnteredForSelfTest() || state.completedTasks.contains(recheckTask.value());
    }, {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"re-check pause"});
    std::optional<uint64_t> recheckLater;
    bool recheckLaterQueued = false;
    if (recheckPaused.conditionMet && HasFileOpsPermanentDeleteBeforeRecheckPauseEnteredForSelfTest())
    {
        recheckLater = scope.StartDelete({location / recheckFolder.filename() / L"x.bin"}, true);
        if (recheckLater.has_value())
        {
            recheckLaterQueued = scope.WaitForAutomaticOverlap(recheckLater.value(), recheckTask.value(), L"later task waits behind the re-check");
            if (auto* task = operations->FindTask(recheckLater.value()))
                task->SetPaused(true);
        }
    }
    ReleaseFileOpsPermanentDeleteBeforeRecheckPauseForSelfTest();
    SetFileOpsPermanentDeleteBeforeRecheckPauseForSelfTest(false);
    const CompletedTaskInfo* recheckEnd = scope.WaitForEnd(recheckTask.value(), L"re-check Delete");
    // Keep the queued successor live to verify the leftover listing's path guard after the Delete ends.
    const uint64_t workingInHeldFolder =
        recheckLater.has_value() ? operations->FindLiveTaskWorkingIn(kPluginIdLocal, (location / recheckFolder.filename()).native()) : 0u;
    const uint64_t workingInOtherFolder = operations->FindLiveTaskWorkingIn(kPluginIdLocal, (location / L"not-held").native());
    if (recheckLater.has_value())
    {
        if (auto* task = operations->FindTask(recheckLater.value()))
        {
            task->RequestCancel();
            task->SetPaused(false);
        }
        static_cast<void>(scope.CancelQuestionsUntilEnd(recheckLater.value(), L"re-check later task end"));
    }
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessRecycleFailEnv.data(), nullptr));
    if (! recheckLater.has_value() || ! recheckLaterQueued || recheckEnd == nullptr || recheckEnd->hr != S_OK || std::filesystem::exists(recheckFolder))
        return reject(std::format(L"the later task did not wait behind the Delete: queued={} deleteHr=0x{:08X} folder={}",
                                  recheckLaterQueued,
                                  recheckEnd != nullptr ? static_cast<unsigned long>(recheckEnd->hr) : 0ul,
                                  std::filesystem::exists(recheckFolder)));
    if (workingInHeldFolder != recheckLater.value() || workingInOtherFolder != 0u)
        return reject(std::format(L"the live-task folder check of the leftover listing was wrong: held={} (expected {}) other={}",
                                  workingInHeldFolder,
                                  recheckLater.value(),
                                  workingInOtherFolder));

    // 4. A task admitted while the delete is about to run (a Copy out of the folder): asked about the delete
    //    (it reads there; no Run at the same time), it waits for its answer and the delete proceeds.
    const std::filesystem::path runFolder = share / L"held-at-delete";
    if (! RecreateEmptyDirectory(runFolder) || ! WriteFilledTestFile(runFolder / L"y.bin", 2048u, 0x56u))
        return reject(L"delete-time fixture unavailable");
    SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(true);
    const auto runTask = scope.StartDelete({location / runFolder.filename()}, false);
    if (! runTask.has_value())
        return reject(L"the delete-time Delete was not admitted");
    const auto runCard = scope.WaitForQuestion(runTask.value(), L"delete-time card");
    if (! runCard.has_value() || ! IsByNameCard(runCard.value()) || ! scope.Answer(runTask.value(), runCard.value(), IdentityLessAction::PermanentDelete))
        return reject(std::format(L"the delete-time card could not be answered: {}", DescribeIdentityLessPrompt(runCard)));
    const auto runPaused = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest() || state.completedTasks.contains(runTask.value());
    }, {.timeout = SelfTest::Scale(kIdentityLessWait), .operationName = L"delete-time pause"});
    std::optional<uint64_t> copyOut;
    bool copyOutQueued = false;
    if (runPaused.conditionMet && HasFileOpsPermanentDeleteBeforeLiveOutputGuardPauseEnteredForSelfTest())
    {
        copyOut = StartFileOperationAndGetId(operations,
                                             FILESYSTEM_COPY,
                                             FolderWindow::Pane::Left,
                                             FolderWindow::Pane::Right,
                                             state.fsLocal,
                                             {location / runFolder.filename() / L"y.bin"},
                                             root / L"copy-out",
                                             FILESYSTEM_FLAG_NONE,
                                             false,
                                             0u,
                                             FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                             false,
                                             state.fsLocal);
        if (copyOut.has_value())
        {
            scope.Track(copyOut.value());
            copyOutQueued = scope.WaitForAutomaticOverlap(copyOut.value(), runTask.value(), L"Copy waits behind the running Delete");
        }
    }
    ReleaseFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest();
    SetFileOpsPermanentDeleteBeforeLiveOutputGuardPauseForSelfTest(false);
    const CompletedTaskInfo* runEnd = scope.CancelQuestionsUntilEnd(runTask.value(), L"delete-time Delete");
    if (copyOut.has_value())
        static_cast<void>(scope.CancelQuestionsUntilEnd(copyOut.value(), L"delete-time Copy end"));
    if (! copyOut.has_value() || ! copyOutQueued || runEnd == nullptr || runEnd->hr != S_OK || std::filesystem::exists(runFolder))
        return reject(std::format(L"the Copy did not wait behind the running Delete: queued={} deleteHr=0x{:08X} folder={}",
                                  copyOutQueued,
                                  runEnd != nullptr ? static_cast<unsigned long>(runEnd->hr) : 0ul,
                                  std::filesystem::exists(runFolder)));
    Debug::Perf::Emit(L"FileOps.SelfTest.IdentityLessFolderChangeAndHolders", L"card,delete,later-edit-waits,running-edit-waits", 0u, 4u, 0u, S_OK);
    return true;
}

// I35 S4 (red-team MEDIUM 2, LOW 6): an open the location refuses with ERROR_NOT_SUPPORTED is a failed
// open (Indeterminate), never an identity-less object: the Delete is refused at Preparing with both
// results and its leftover is refused by the touch guard instead of being handed to a by-name card. A
// Pack or Unpack cleanup (a consent captured before the task) never deletes by name: it keeps the
// refusal of a root it cannot identify, and nothing is deleted.
[[nodiscard]] bool RunDeleteIdentityLessOpenFailureAndArchiveOriginChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Identity-less open failure and archive cleanup: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const LoopbackShareStatus uncStatus = ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");

    const std::filesystem::path root = state.tempRoot / L"identity-less-open-archive";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot                = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path location = uncStatus == LoopbackShareStatus::Reachable ? LoopbackShareAlias(root) : root;
    IdentityLessCaseScope scope(state, operations);
    if (! IdentityLessCaseScope::MakeIdentityLess(location))
        return reject(L"the identity-less injection could not be configured");

    // 1. The delete bind's open fails with ERROR_NOT_SUPPORTED: refused at Preparing as a failed open.
    const std::filesystem::path refused = root / L"open-refused.bin";
    if (! WriteFilledTestFile(refused, 4096u, 0x61u) ||
        SetEnvironmentVariableW(kIdentityLessBindOpenNotSupportedEnv.data(), (location / refused.filename()).c_str()) == FALSE)
        return reject(L"open-failure fixture unavailable");
    const auto refusedTask = scope.StartDelete({location / refused.filename()}, false);
    if (! refusedTask.has_value())
        return reject(L"the open-failure Delete was not admitted");
    const auto refusedQuestion = scope.WaitForQuestion(refusedTask.value(), L"open-failure Delete");
    if (refusedQuestion.has_value())
    {
        static_cast<void>(scope.CancelQuestionsUntilEnd(refusedTask.value(), L"open-failure Delete question"));
        return reject(std::format(L"an open that failed with ERROR_NOT_SUPPORTED was offered a question: {}", DescribeIdentityLessPrompt(refusedQuestion)));
    }
    const CompletedTaskInfo* refusedEnd = scope.WaitForEnd(refusedTask.value(), L"open-failure Delete");
    const auto refusedSummary           = FindIdentityLessSummary(operations, refusedTask.value());
    const std::wstring openFailedText   = std::format(L"openHr=0x{:08X}", static_cast<unsigned long>(HRESULT_FROM_WIN32(ERROR_OPEN_FAILED)));
    const bool refusedLogged            = refusedSummary.has_value() && std::ranges::any_of(refusedSummary->issueDiagnostics,
                                                                                            [&](const IdentityLessDiagnostic& issue) noexcept
    {
        return issue.category == L"preparation.deleteRoot" && issue.message.find(openFailedText) != std::wstring::npos &&
               issue.message.find(L"identityHr=not queried") != std::wstring::npos;
    });
    if (refusedEnd == nullptr || refusedEnd->hr != HRESULT_FROM_WIN32(ERROR_OPEN_FAILED) || ! refusedLogged || ! FileSizeEquals(refused, 4096u))
        return reject(std::format(L"an open that failed with ERROR_NOT_SUPPORTED was not refused as a failed open: hr=0x{:08X} logged={} exists={} "
                                  L"issues=[{}]",
                                  refusedEnd != nullptr ? static_cast<unsigned long>(refusedEnd->hr) : 0ul,
                                  refusedLogged,
                                  std::filesystem::exists(refused),
                                  refusedSummary.has_value() ? DescribeIdentityLessIssues(refusedSummary.value()) : std::wstring(L"<no summary>")));

    // 2. A leftover whose open fails the same way is refused by the touch guard, never handed off.
    const std::filesystem::path leftover = root / L"movie.mkv.00112233445566778899aabbccddeeff_0.rs-tmp";
    if (! WriteFilledTestFile(leftover, 4096u, 0x62u) ||
        SetEnvironmentVariableW(kIdentityLessBindOpenNotSupportedEnv.data(), (location / leftover.filename()).c_str()) == FALSE)
        return reject(L"open-failure leftover fixture unavailable");
    HostResetTestPromptRequestCount();
    HostSetTestPromptResultOverride(HOST_PROMPT_RESULT_CANCEL);
    uint64_t leftoverTaskId  = 0u;
    const HRESULT leftoverHr = operations->AdmitOperation(FILESYSTEM_DELETE,
                                                          FolderWindow::Pane::Left,
                                                          std::nullopt,
                                                          state.fsLocal,
                                                          {location / leftover.filename()},
                                                          {},
                                                          FILESYSTEM_FLAG_RECURSIVE,
                                                          false,
                                                          0u,
                                                          FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                          false,
                                                          nullptr,
                                                          &leftoverTaskId);
    HostClearTestPromptResultOverride();
    if (leftoverTaskId != 0u)
        scope.Track(leftoverTaskId);
    HostPromptDebugSnapshot leftoverPrompt{};
    const bool leftoverPromptSeen = HostGetTestLastPromptDebugSnapshot(leftoverPrompt);
    if (leftoverHr != FolderWindow::kFileOperationRefusedAlreadyReported || leftoverTaskId != 0u || HostGetTestPromptRequestCount() != 1u ||
        ! leftoverPromptSeen || leftoverPrompt.presentation != HOST_PROMPT_PRESENTATION_ARTIFACT_BLOCKED || ! FileSizeEquals(leftover, 4096u))
        return reject(std::format(L"a leftover whose open failed with ERROR_NOT_SUPPORTED was handed off instead of refused: hr=0x{:08X} task={} "
                                  L"prompts={} presentation={} exists={}",
                                  static_cast<unsigned long>(leftoverHr),
                                  leftoverTaskId,
                                  HostGetTestPromptRequestCount(),
                                  static_cast<unsigned int>(leftoverPrompt.presentation),
                                  std::filesystem::exists(leftover)));
    static_cast<void>(SetEnvironmentVariableW(kIdentityLessBindOpenNotSupportedEnv.data(), nullptr));

    // 3. Pack and Unpack cleanups carry a consent captured before the task: never by name.
    for (const FileOperations::DeleteOrigin origin : {FileOperations::DeleteOrigin::PackCleanup, FileOperations::DeleteOrigin::UnpackCleanup})
    {
        const bool pack                    = origin == FileOperations::DeleteOrigin::PackCleanup;
        const std::filesystem::path victim = root / (pack ? L"packed.bin" : L"unpacked.bin");
        if (! WriteFilledTestFile(victim, 4096u, pack ? 0x63u : 0x64u))
            return reject(L"archive cleanup fixture unavailable");
        const uint64_t promptCount = HostGetTestPromptRequestCount();
        uint64_t cleanupTaskId     = 0u;
        const HRESULT cleanupHr    = operations->AdmitOperation(FILESYSTEM_DELETE,
                                                                FolderWindow::Pane::Left,
                                                                std::nullopt,
                                                                state.fsLocal,
                                                                {location / victim.filename()},
                                                                {},
                                                                pack ? FILESYSTEM_FLAG_RECURSIVE : FILESYSTEM_FLAG_NONE,
                                                                false,
                                                                0u,
                                                                FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                                false,
                                                                nullptr,
                                                                &cleanupTaskId,
                                                                {},
                                                                {},
                                                                {},
                                                                {},
                                                                std::nullopt,
                                                                origin,
                                                                FileOperations::ConsentKind::ArchiveDeleteAfter);
        if (cleanupHr != HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) || cleanupTaskId != 0u || HostGetTestPromptRequestCount() != promptCount ||
            ! FileSizeEquals(victim, 4096u))
            return reject(L"Archive cleanup without an exact source receipt must keep the file and publish no task or question.");
    }
    Debug::Perf::Emit(
        L"FileOps.SelfTest.IdentityLessOpenFailureAndArchiveOrigins", L"open=refused;leftover=blocked;pack=refused;unpack=refused", 0u, 4u, 0u, S_OK);
    return true;
}
