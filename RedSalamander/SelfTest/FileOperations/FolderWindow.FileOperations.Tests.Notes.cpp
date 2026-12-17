// I35 S1 (Specs/Plans/Done/FileOperations_CopyMoveUxAndReliabilityReview_2026-10-11.md, section 5):
// questions, decisions and expected outcomes are Information notes, never counted warnings; the
// informational-notes setting changes only what is shown; metadata outcomes classify alike on the
// host bridge and the provider-native Copy routes.

namespace
{
using NotesTask           = FolderWindow::FileOperationState::Task;
using NotesSeverity       = FolderWindow::FileOperationState::DiagnosticSeverity;
using NotesSummary        = FolderWindow::FileOperationState::CompletedTaskSummary;
using NotesDiagnostic     = FolderWindow::FileOperationState::TaskDiagnosticEntry;
constexpr auto kNotesWait = std::chrono::seconds(30);

[[nodiscard]] std::optional<NotesSummary> FindNotesCompletedSummary(FolderWindow::FileOperationState* operations, uint64_t taskId)
{
    std::vector<NotesSummary> summaries;
    operations->CollectCompletedTasks(summaries);
    const auto found = std::ranges::find_if(summaries, [taskId](const NotesSummary& summary) noexcept { return summary.taskId == taskId; });
    if (found == summaries.end())
        return std::nullopt;
    return *found;
}

[[nodiscard]] size_t CountNotesDiagnostics(const NotesSummary& summary, std::wstring_view category, NotesSeverity severity) noexcept
{
    return static_cast<size_t>(std::ranges::count_if(
        summary.issueDiagnostics, [&](const NotesDiagnostic& issue) noexcept { return issue.category == category && issue.severity == severity; }));
}

[[nodiscard]] bool HasNotesProblemDiagnostic(const NotesSummary& summary, std::wstring_view prefix) noexcept
{
    return std::ranges::any_of(summary.issueDiagnostics, [&](const NotesDiagnostic& issue) noexcept {
        return issue.category.starts_with(prefix) && (issue.severity == NotesSeverity::Warning || issue.severity == NotesSeverity::Error);
    });
}

[[nodiscard]] std::wstring DescribeNotesDiagnostics(const NotesSummary& summary)
{
    std::wstring text;
    for (const NotesDiagnostic& issue : summary.issueDiagnostics)
    {
        if (! text.empty())
            text += L"; ";
        text += std::format(L"{}:{}:0x{:08X}", issue.category, static_cast<unsigned int>(issue.severity), static_cast<unsigned long>(issue.status));
    }
    return text;
}

[[nodiscard]] bool WriteNotesStream(const std::filesystem::path& file, std::wstring_view stream, std::string_view payload) noexcept
{
    const std::wstring target = MakeExtendedPathForSelfTest(file) + L":" + std::wstring(stream);
    wil::unique_hfile handle(
        CreateFileW(target.c_str(), GENERIC_WRITE, FILE_SHARE_READ | FILE_SHARE_DELETE, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr));
    DWORD written = 0u;
    return handle && WriteFile(handle.get(), payload.data(), static_cast<DWORD>(payload.size()), &written, nullptr) != FALSE &&
           written == static_cast<DWORD>(payload.size());
}

[[nodiscard]] std::optional<std::string> ReadNotesStream(const std::filesystem::path& file, std::wstring_view stream)
{
    const std::wstring target = MakeExtendedPathForSelfTest(file) + L":" + std::wstring(stream);
    wil::unique_hfile handle(CreateFileW(
        target.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
    if (! handle)
        return std::nullopt;
    std::string payload(4096u, '\0');
    DWORD read = 0u;
    if (ReadFile(handle.get(), payload.data(), static_cast<DWORD>(payload.size()), &read, nullptr) == FALSE)
        return std::nullopt;
    payload.resize(read);
    return payload;
}

// Grants a test-only principal (Guests) read access that every new child inherits, so a copied
// file's DACL differs from its source's only by destination inheritance.
[[nodiscard]] bool AddInheritableGuestsReadForNotes(const std::filesystem::path& directory) noexcept
{
    std::array<std::byte, SECURITY_MAX_SID_SIZE> sid{};
    DWORD sidBytes = static_cast<DWORD>(sid.size());
    if (! CreateWellKnownSid(WinBuiltinGuestsSid, nullptr, sid.data(), &sidBytes))
        return false;
    PACL existing                 = nullptr;
    PSECURITY_DESCRIPTOR rawOwner = nullptr;
    if (GetNamedSecurityInfoW(directory.c_str(), SE_FILE_OBJECT, DACL_SECURITY_INFORMATION, nullptr, nullptr, &existing, nullptr, &rawOwner) != ERROR_SUCCESS ||
        rawOwner == nullptr)
        return false;
    wil::unique_hlocal_ptr<void> descriptor(rawOwner);
    EXPLICIT_ACCESSW grant{};
    grant.grfAccessPermissions = FILE_GENERIC_READ;
    grant.grfAccessMode        = GRANT_ACCESS;
    grant.grfInheritance       = SUB_CONTAINERS_AND_OBJECTS_INHERIT;
    grant.Trustee.TrusteeForm  = TRUSTEE_IS_SID;
    grant.Trustee.TrusteeType  = TRUSTEE_IS_WELL_KNOWN_GROUP;
    grant.Trustee.ptstrName    = reinterpret_cast<wchar_t*>(sid.data());
    PACL merged                = nullptr;
    if (SetEntriesInAclW(1u, &grant, existing, &merged) != ERROR_SUCCESS || merged == nullptr)
        return false;
    wil::unique_hlocal_ptr<ACL> ownedMerged(merged);
    return SetNamedSecurityInfoW(const_cast<wchar_t*>(directory.c_str()), SE_FILE_OBJECT, DACL_SECURITY_INFORMATION, nullptr, nullptr, merged, nullptr) ==
           ERROR_SUCCESS;
}

// Replaces a source file's DACL with a protected one (Everyone: full control, nothing inherited),
// the shape a user creates with "Disable inheritance".
[[nodiscard]] bool ProtectDaclForNotes(const std::filesystem::path& file) noexcept
{
    std::array<std::byte, SECURITY_MAX_SID_SIZE> sid{};
    DWORD sidBytes = static_cast<DWORD>(sid.size());
    if (! CreateWellKnownSid(WinWorldSid, nullptr, sid.data(), &sidBytes))
        return false;
    EXPLICIT_ACCESSW grant{};
    grant.grfAccessPermissions = FILE_ALL_ACCESS;
    grant.grfAccessMode        = SET_ACCESS;
    grant.grfInheritance       = NO_INHERITANCE;
    grant.Trustee.TrusteeForm  = TRUSTEE_IS_SID;
    grant.Trustee.TrusteeType  = TRUSTEE_IS_WELL_KNOWN_GROUP;
    grant.Trustee.ptstrName    = reinterpret_cast<wchar_t*>(sid.data());
    PACL dacl                  = nullptr;
    if (SetEntriesInAclW(1u, &grant, nullptr, &dacl) != ERROR_SUCCESS || dacl == nullptr)
        return false;
    wil::unique_hlocal_ptr<ACL> ownedDacl(dacl);
    return SetNamedSecurityInfoW(const_cast<wchar_t*>(file.c_str()),
                                 SE_FILE_OBJECT,
                                 DACL_SECURITY_INFORMATION | PROTECTED_DACL_SECURITY_INFORMATION,
                                 nullptr,
                                 nullptr,
                                 dacl,
                                 nullptr) == ERROR_SUCCESS;
}

// Owns the settings, prompt and popup state a Notes case changes, and every task it starts.
class NotesCaseScope final
{
public:
    NotesCaseScope(SelfTestState& state, FolderWindow* folder, FolderWindow::FileOperationState* operations) noexcept
        : _state(state),
          _folder(folder),
          _operations(operations)
    {
        auto& settings = EnsureFileOperationsSettingsForSelfTest();
        _showNotes     = settings.showInformationalNotes;
        _infoEnabled   = settings.diagnosticsInfoEnabled;
        _verify        = settings.verifyAfterCopy;
        _autoDismiss   = operations->GetAutoDismissSuccess();
        _originalPopup = operations->GetPopupHwndForSelfTest();
        operations->SetAutoDismissSuccess(false);
    }
    NotesCaseScope(const NotesCaseScope&)            = delete;
    NotesCaseScope& operator=(const NotesCaseScope&) = delete;
    ~NotesCaseScope()
    {
        const bool quiet = CancelOutstandingSelfTestOperations(_operations);
        for (const uint64_t taskId : _tasks)
        {
            if (quiet)
            {
                _operations->DismissCompletedTask(taskId);
                _operations->DebugRemoveDiagnosticsForTask(taskId);
                _state.completedTasks.erase(taskId);
            }
        }
        auto& settings                  = EnsureFileOperationsSettingsForSelfTest();
        settings.showInformationalNotes = _showNotes;
        settings.diagnosticsInfoEnabled = _infoEnabled;
        settings.verifyAfterCopy        = _verify;
        _operations->SetAutoDismissSuccess(_autoDismiss);
        static_cast<void>(_operations->DebugFlushPendingSettingsSaveForSelfTest(5'000u));
        if (quiet && ! _originalPopup && _operations->GetPopupHwndForSelfTest())
            _operations->DebugResetPopupForSelfTest();
    }

    // Starts a Copy, answers its one conflict prompt when asked, and waits for the retired task.
    [[nodiscard]] uint64_t RunCopy(std::vector<std::filesystem::path> sources,
                                   const std::filesystem::path& destination,
                                   std::optional<NotesTask::ConflictAction> answer         = std::nullopt,
                                   FileSystemFlags flags                                   = FILESYSTEM_FLAG_RECURSIVE,
                                   std::optional<NotesTask::ConflictBucket> expectedBucket = std::nullopt)
    {
        const uint64_t taskId = StartCopy(std::move(sources), destination, flags);
        if (taskId == 0u)
            return 0u;
        if (answer.has_value())
        {
            std::optional<NotesTask::ConflictPromptState> prompt;
            const auto asked = RedSalamander::TestSupport::PumpMessagesUntil(
                [&]() noexcept
            {
                prompt = TryGetConflictPromptCopy(_operations->FindTask(taskId));
                return (prompt && (! expectedBucket || (prompt->buttonsPublishable && ! prompt->metadataLoading))) || _state.completedTasks.contains(taskId);
            },
                {.timeout = SelfTest::Scale(kNotesWait), .operationName = L"Notes conflict prompt"});
            NotesTask* task = _operations->FindTask(taskId);
            if (! asked.conditionMet || ! prompt.has_value() || task == nullptr ||
                (expectedBucket && (prompt->bucket != *expectedBucket || ! prompt->deferredConsent || ! PromptHasAction(*prompt, *answer))) ||
                ! task->SubmitConflictDecision(prompt->generation, *answer, false))
                return 0u;
        }
        const auto done = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
            return _state.completedTasks.contains(taskId) && _operations->FindTask(taskId) == nullptr;
        }, {.timeout = SelfTest::Scale(kNotesWait), .operationName = L"Notes task completion"});
        return done.conditionMet ? taskId : 0u;
    }

    struct Answer
    {
        NotesTask::ConflictAction action;
        bool applyToAll = false;
    };

    [[nodiscard]] uint64_t RunCopyWithDecisions(const std::filesystem::path& sourceFolder,
                                                const std::filesystem::path& destination,
                                                size_t expectedQuestions,
                                                auto&& decide,
                                                FileSystemFlags flags = FILESYSTEM_FLAG_RECURSIVE)
    {
        const uint64_t taskId = StartCopy({sourceFolder}, destination, flags);
        if (taskId == 0u)
            return 0u;

        uint64_t generation = 0u;
        size_t answered     = 0u;
        bool unexpected     = false;
        const auto done     = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* task        = _operations->FindTask(taskId);
            const auto prompt = TryGetConflictPromptCopy(task);
            if (task && prompt && prompt->buttonsPublishable && ! prompt->metadataLoading && prompt->generation != generation)
            {
                const auto answer = answered < expectedQuestions ? decide(*prompt) : std::nullopt;
                if (! answer || ! task->SubmitConflictDecision(prompt->generation, answer->action, answer->applyToAll))
                {
                    AppendLog(std::format(L"Notes native metadata: unexpected question {} mask=0x{:X} for '{}'.",
                                          static_cast<unsigned int>(prompt->bucket),
                                          prompt->decisionScope.metadataLossMask,
                                          prompt->sourcePath));
                    unexpected = true;
                    task->RequestCancel();
                }
                else
                {
                    ++answered;
                }
                generation = prompt->generation;
            }
            return task == nullptr && _state.completedTasks.contains(taskId);
        },
            {.timeout = SelfTest::Scale(kNotesWait), .operationName = L"Notes Native Copy metadata consent"});
        return done.conditionMet && ! unexpected && answered == expectedQuestions ? taskId : 0u;
    }

private:
    [[nodiscard]] uint64_t StartCopy(std::vector<std::filesystem::path> sources, const std::filesystem::path& destination, FileSystemFlags flags)
    {
        const auto admitted = StartFileOperationAndGetId(_operations,
                                                         FILESYSTEM_COPY,
                                                         FolderWindow::Pane::Left,
                                                         FolderWindow::Pane::Right,
                                                         _state.fsLocal,
                                                         std::move(sources),
                                                         destination,
                                                         flags,
                                                         false,
                                                         0u,
                                                         FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! admitted)
            return 0u;
        _tasks.push_back(*admitted);
        return *admitted;
    }

    SelfTestState& _state;
    FolderWindow* _folder                         = nullptr;
    FolderWindow::FileOperationState* _operations = nullptr;
    std::vector<uint64_t> _tasks;
    HWND _originalPopup = nullptr;
    bool _showNotes     = false;
    bool _infoEnabled   = true;
    bool _verify        = false;
    bool _autoDismiss   = false;
};

// Whether the actual Issues pane projects any row for the task under the current setting.
[[nodiscard]] bool NotesIssuesPaneShowsTask(SelfTestState& state, FolderWindow* folder, FolderWindow::FileOperationState* operations, uint64_t taskId) noexcept
{
    auto lifetime = std::make_shared<int>(1);
    wil::unique_hwnd issues(FileOperationsIssuesPane::Create(operations, folder, state.mainWindow, lifetime));
    const auto close = wil::scope_exit([&]() noexcept
    {
        lifetime.reset();
        issues.reset();
    });
    return issues && FileOperationsIssuesPane::SelfTestSelectTask(issues.get(), taskId);
}

[[nodiscard]] bool NotesProjectableTask(FolderWindow::FileOperationState* operations, uint64_t taskId) noexcept
{
    std::vector<uint64_t> projectable;
    operations->CollectProjectableIssueTaskIds(projectable);
    return std::ranges::find(projectable, taskId) != projectable.end();
}
} // namespace

// R5.1-R5.3, R5.6: a question answered without a failure, a skip the user chose and a log-verbosity
// setting never become counted warnings; a real failure still does.
[[nodiscard]] bool RunFileOpsNotesSeverityChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Notes severity: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path root = state.tempRoot / L"notes-severity";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    NotesCaseScope scope(state, folder, operations);
    auto& settings = EnsureFileOperationsSettingsForSelfTest();

    // 1. Copy onto an existing file, answer Replace: the question is a note, the task is Done and
    //    auto-dismissable, and the question row is hidden unless the setting shows notes.
    const auto replaceSource      = root / L"replace-src" / L"payload.bin";
    const auto replaceDestination = root / L"replace-dst";
    if (! WriteTestFile(replaceSource, 4096u) || ! RecreateEmptyDirectory(replaceDestination) || ! WriteTestFile(replaceDestination / L"payload.bin", 512u))
        return reject(L"Replace fixture unavailable");
    settings.showInformationalNotes = false;
    const uint64_t replaceTask      = scope.RunCopy({replaceSource}, replaceDestination, NotesTask::ConflictAction::Overwrite);
    const auto replaced             = replaceTask != 0u ? FindNotesCompletedSummary(operations, replaceTask) : std::nullopt;
    if (! replaced.has_value())
        return reject(L"Replace Copy did not complete");
    const bool questionKept = std::ranges::any_of(replaced->issueDiagnostics, [](const NotesDiagnostic& issue) noexcept {
        return issue.conflictPrompt.has_value() && issue.severity == NotesSeverity::Info;
    });
    if (replaced->resultHr != S_OK || replaced->warningCount != 0u || replaced->errorCount != 0u || replaced->noteCount == 0u || ! questionKept ||
        replaced->terminalCollision || ! IsAutoDismissableFileOperationCompletion(replaced->resultHr, replaced->warningCount, replaced->errorCount, false) ||
        ! FilesEqualBytes(replaceSource, replaceDestination / L"payload.bin"))
        return reject(std::format(L"answered Replace counted as a problem: hr=0x{:08X} warnings={} errors={} notes={} diagnostics=[{}]",
                                  static_cast<unsigned long>(replaced->resultHr),
                                  replaced->warningCount,
                                  replaced->errorCount,
                                  replaced->noteCount,
                                  DescribeNotesDiagnostics(replaced.value())));
    if (NotesProjectableTask(operations, replaceTask) || NotesIssuesPaneShowsTask(state, folder, operations, replaceTask))
        return reject(L"an answered question projected an Issues row with informational notes hidden");
    settings.showInformationalNotes = true;
    if (! NotesProjectableTask(operations, replaceTask) || ! NotesIssuesPaneShowsTask(state, folder, operations, replaceTask))
        return reject(L"an answered question did not project its Issues row with informational notes shown");
    settings.showInformationalNotes = false;

    // 2. A chosen Skip is Completed, even with informational logging off. Its note survives,
    //    and the user's auto-dismiss setting controls the lifetime of the card.
    const auto skipDestination = root / L"skip-dst";
    if (! RecreateEmptyDirectory(skipDestination) || ! WriteTestFile(skipDestination / L"payload.bin", 512u))
        return reject(L"Skip fixture unavailable");
    settings.diagnosticsInfoEnabled = false;
    const uint64_t skipTask         = scope.RunCopy({replaceSource}, skipDestination, NotesTask::ConflictAction::Skip);
    settings.diagnosticsInfoEnabled = true;
    const auto skipped              = skipTask != 0u ? FindNotesCompletedSummary(operations, skipTask) : std::nullopt;
    if (! skipped.has_value())
        return reject(L"Skip Copy did not complete");
    const size_t skipNotes = CountNotesDiagnostics(skipped.value(), L"task.skippedAtRequest", NotesSeverity::Info);
    if ((skipped->resultHr != S_FALSE && skipped->resultHr != HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)) || skipped->warningCount != 0u ||
        skipped->errorCount != 0u || skipped->skippedItemCount != 1u || ! skipped->partialExplainedByUserSkips || skipNotes != 1u ||
        ! skipped->quietUserChoice || skipped->skippedWorkItemCount != 1u || skipped->failedWorkItemCount != 0u ||
        ! IsAutoDismissableFileOperationCompletion(skipped->resultHr, skipped->warningCount, skipped->errorCount, false, skipped->quietUserChoice) ||
        ! FileSizeEquals(skipDestination / L"payload.bin", 512u))
        return reject(std::format(L"a user Skip was not a retained Information note: hr=0x{:08X} warnings={} errors={} skipped={} explained={} "
                                  L"skipNotes={} diagnostics=[{}]",
                                  static_cast<unsigned long>(skipped->resultHr),
                                  skipped->warningCount,
                                  skipped->errorCount,
                                  skipped->skippedItemCount,
                                  skipped->partialExplainedByUserSkips,
                                  skipNotes,
                                  DescribeNotesDiagnostics(skipped.value())));

    const auto originalDestination = skipDestination / L"payload.bin";
    const auto lastWrite           = [](const std::filesystem::path& path) noexcept -> __int64
    {
        WIN32_FILE_ATTRIBUTE_DATA data{};
        if (! GetFileAttributesExW(path.c_str(), GetFileExInfoStandard, &data))
            return 0;
        ULARGE_INTEGER ticks{};
        ticks.LowPart  = data.ftLastWriteTime.dwLowDateTime;
        ticks.HighPart = data.ftLastWriteTime.dwHighDateTime;
        return static_cast<__int64>(ticks.QuadPart);
    };
    const auto& collision = skipped->terminalCollision;
    if (! collision || ! collision->source.sizeKnown || collision->source.sizeBytes != 4096u || collision->source.lastWriteTime != lastWrite(replaceSource) ||
        ! collision->destination.sizeKnown || collision->destination.sizeBytes != 512u ||
        collision->destination.lastWriteTime != lastWrite(originalDestination))
        return reject(L"the completed Skip did not retain the shown file collision facts");

    // Exercise completion with the same known facts and with stale or unknown
    // receipts. Only the exact failed replacement may expose the observation.
    enum class CollisionReceipt : uint8_t
    {
        ExactFailure,
        EarlierPrompt,
        UnmatchedReceipt,
        UnknownPublication,
    };
    for (const auto receipt :
         {CollisionReceipt::ExactFailure, CollisionReceipt::EarlierPrompt, CollisionReceipt::UnmatchedReceipt, CollisionReceipt::UnknownPublication})
    {
        auto compareTaskStorage    = std::make_unique<NotesTask>(*operations);
        auto& compareTask          = *compareTaskStorage;
        compareTask._taskId        = 0x7E57'B200'0000'0000ull + static_cast<uint64_t>(receipt);
        compareTask._operation     = FILESYSTEM_COPY;
        compareTask._executionMode = FolderWindow::FileOperationState::ExecutionMode::PerItem;
        compareTask._sourcePaths   = {replaceSource};
        compareTask.InitializeSourceItemResultBuilders();
        compareTask.MarkSourceItemMutationPossible(0u);
        constexpr uint64_t generation                     = 2u;
        compareTask._conflictArbiter.nextPromptGeneration = generation + (receipt == CollisionReceipt::EarlierPrompt ? 1u : 0u);
        NotesDiagnostic shown{};
        shown.taskId                    = compareTask._taskId;
        shown.operation                 = FILESYSTEM_COPY;
        shown.sourcePath                = replaceSource.native();
        shown.destinationPath           = originalDestination.native();
        shown.conflictPrompt            = FileOperations::ConflictPromptObservation{generation, FileOperations::ConflictClass::RegularFileExists, 0u};
        shown.conflictPrompt->itemFacts = *collision;
        shown.acceptedDecision.emplace();
        shown.acceptedDecision->taskId           = shown.taskId;
        shown.acceptedDecision->sourceItemIndex  = 0u;
        shown.acceptedDecision->promptGeneration = generation;
        shown.acceptedDecision->action           = FileOperations::ConflictAction::Overwrite;
        shown.acceptedDecision->scope.bucket     = FileOperations::ConflictClass::RegularFileExists;
        operations->EnqueueTaskDiagnostic(std::move(shown));
        const auto diagnosticsCleanup = wil::scope_exit([&]() noexcept
        {
            operations->DismissCompletedTask(compareTask._taskId);
            operations->DebugRemoveDiagnosticsForTask(compareTask._taskId);
        });

        FileOperations::FileOperationItemResult item{};
        item.sourceIndex          = 0u;
        item.finalSourcePath      = replaceSource.native();
        item.finalDestinationPath = originalDestination.native();
        item.completion           = FileOperations::ItemCompletion::Failed;
        item.status               = HRESULT_FROM_WIN32(ERROR_WRITE_FAULT);
        item.publication =
            receipt == CollisionReceipt::UnknownPublication ? FileOperations::PublicationState::Unknown : FileOperations::PublicationState::NotPublished;
        item.conflictObservation =
            FileOperations::ConflictObservationReference{compareTask._taskId, receipt == CollisionReceipt::UnmatchedReceipt ? generation + 1u : generation};
        if (! compareTask.StoreTypedItemResult(std::move(item)))
            return reject(L"could not store the terminal failure receipt");
        compareTask._resultHr.store(compareTask.FinalizeTypedItemResults(HRESULT_FROM_WIN32(ERROR_WRITE_FAULT)), std::memory_order_release);
        const auto summary = operations->DebugRecordCompletedTaskForSelfTest(compareTask);
        if (static_cast<bool>(summary.terminalCollision) != (receipt == CollisionReceipt::ExactFailure) ||
            (summary.terminalCollision && summary.terminalCollision->destination.sizeBytes != 512u))
            return reject(L"the terminal card projected an earlier or unconfirmed comparison, or lost its exact failure comparison");
    }

    operations->DebugEnsurePopupVisibleForSelfTest();
    using namespace FileOperationsPopupInternal;
    const auto comparison = FileOperations::BuildConflictObservedTexts(FILESYSTEM_COPY, *collision);
    const HWND popup      = operations->GetPopupHwndForSelfTest();
    PopupLayoutDebugSnapshot layout{};
    layout.taskId = skipTask;
    if (IsWindowVisible(popup) && DebugGetFileOperationsPopupLayoutSnapshot(popup, layout) && layout.usesDxUiHost && ! layout.failureSurfaceActive &&
        ! layout.footerOnly)
    {
        if (layout.completedGroupToggleVisible && ! layout.completedGroupExpanded &&
            ! DebugInvokeFileOperationsPopup(popup, {PopupHitTest::Kind::CompletedGroupToggle}))
            return reject(L"could not expand the completed group for the file collision facts");
        if (! DebugGetFileOperationsPopupLayoutSnapshot(popup, layout) ||
            (layout.taskCollapsed && ! DebugInvokeFileOperationsPopup(popup, {PopupHitTest::Kind::TaskToggleCollapse, skipTask})))
            return reject(L"could not expand the completed file collision card");
        const auto painted = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
            return DebugGetFileOperationsPopupLayoutSnapshot(popup, layout) && layout.taskTerminalFactsVisible && layout.taskTerminalFactsFits;
        }, {.timeout = SelfTest::Scale(std::chrono::seconds(3)), .operationName = L"completed collision comparison"});
        if (! painted.conditionMet || comparison.source.empty() || comparison.destination.empty() ||
            ! layout.taskTerminalFactsText.contains(comparison.source) || ! layout.taskTerminalFactsText.contains(comparison.destination) ||
            layout.taskTerminalFactsHostedName != layout.taskTerminalFactsText)
            return reject(L"the completed card did not paint and expose both sides of the collision");
    }
    for (const bool showNotes : {false, true})
    {
        settings.showInformationalNotes = showNotes;
        FileOperationsPopupInternal::TaskSnapshot card{};
        if (! TryGetPopupTaskSnapshot(operations, skipTask, card) || ! card.finished || ! card.completedSummaryProjected ||
            card.statusKind != FileOperationsPopupInternal::TaskSnapshot::StatusKind::Done || card.warningCount != 0u || card.errorCount != 0u ||
            card.resultSummary != LoadStringResource(nullptr, IDS_FILEOPS_RESULT_SKIPPED) || card.terminalCollision != collision ||
            card.showInformationalNotes != showNotes || NotesProjectableTask(operations, skipTask) != showNotes)
            return reject(L"the completed Skip card or its optional note disagrees with the decision");

        operations->SetAutoDismissSuccess(true);
        const uint64_t dismissed = scope.RunCopy({replaceSource}, skipDestination, NotesTask::ConflictAction::Skip);
        operations->SetAutoDismissSuccess(false);
        if (dismissed == 0u || FindNotesCompletedSummary(operations, dismissed).has_value() || ! FileSizeEquals(skipDestination / L"payload.bin", 512u))
            return reject(L"auto-dismiss did not retire an ordinary Skip while preserving the original destination");
    }
    settings.showInformationalNotes = false;

    // 3. A real failure without any skip still counts: one root cannot be opened (another program holds
    //    it exclusively) and continue-on-error keeps going without a prompt; the other completes. The
    //    task is Partial with a counted problem.
    const auto failSourceA     = root / L"fail-src" / L"a.bin";
    const auto failSourceB     = root / L"fail-src" / L"b.bin";
    const auto failDestination = root / L"fail-dst";
    if (! WriteTestFile(failSourceA, 2048u) || ! WriteTestFile(failSourceB, 2048u) || ! RecreateEmptyDirectory(failDestination))
        return reject(L"failure fixture unavailable");
    wil::unique_hfile exclusive(
        CreateFileW(MakeExtendedPathForSelfTest(failSourceB).c_str(), GENERIC_READ, 0u, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
    if (! exclusive)
        return reject(L"failure fixture could not hold its source exclusively");
    // The same untouched refusal must stay quiet only when the user explicitly
    // chose Skip. The automatic continuation below must still retain a failure.
    const auto keptDestination = root / L"locked-skip";
    if (! RecreateEmptyDirectory(keptDestination))
        return reject(L"locked Skip destination unavailable");
    const auto keptTask = scope.RunCopy({failSourceA, failSourceB}, keptDestination, NotesTask::ConflictAction::Skip);
    const auto kept     = keptTask != 0u ? FindNotesCompletedSummary(operations, keptTask) : std::nullopt;
    std::error_code keptError;
    if (! kept || ! kept->quietUserChoice || kept->warningCount != 0u || kept->errorCount != 0u || kept->skippedWorkItemCount != 1u ||
        kept->completedWorkItemCount != 1u || kept->failedWorkItemCount != 0u || ! FilesEqualBytes(failSourceA, keptDestination / L"a.bin") ||
        std::filesystem::exists(keptDestination / L"b.bin", keptError) || keptError ||
        ! std::ranges::any_of(kept->issueDiagnostics, [](const NotesDiagnostic& issue) noexcept {
        return issue.conflictPrompt && issue.conflictPrompt->bucket == NotesTask::ConflictBucket::SharingViolation && issue.severity == NotesSeverity::Info;
    }))
        return reject(L"Skip of a locked file must keep the original and the reason without a warning or a destination");
    const uint64_t failTask = scope.RunCopy(
        {failSourceA, failSourceB}, failDestination, std::nullopt, static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR));
    exclusive.reset();
    const auto failed = failTask != 0u ? FindNotesCompletedSummary(operations, failTask) : std::nullopt;
    if (! failed.has_value())
        return reject(L"failure Copy did not complete");
    if (failed->resultHr != HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) || failed->warningCount + failed->errorCount == 0u || failed->partialExplainedByUserSkips ||
        failed->quietUserChoice || failed->skippedWorkItemCount != 0u || failed->failedWorkItemCount != 1u || failed->completedWorkItemCount != 1u ||
        CountNotesDiagnostics(failed.value(), L"task.skippedAtRequest", NotesSeverity::Info) != 0u ||
        IsAutoDismissableFileOperationCompletion(failed->resultHr, failed->warningCount, failed->errorCount, false))
        return reject(std::format(L"a partial with a real failure lost its counted problem: hr=0x{:08X} warnings={} errors={} explained={} diagnostics=[{}]",
                                  static_cast<unsigned long>(failed->resultHr),
                                  failed->warningCount,
                                  failed->errorCount,
                                  failed->partialExplainedByUserSkips,
                                  DescribeNotesDiagnostics(failed.value())));

    // At summary projection, contrast a canceled in-flight item with a root that was never dispatched after fail-fast.
    using Completion              = FileOperations::ItemCompletion;
    using Publication             = FileOperations::PublicationState;
    constexpr HRESULT canceled    = HRESULT_FROM_WIN32(ERROR_CANCELLED);
    constexpr HRESULT writeFailed = HRESULT_FROM_WIN32(ERROR_WRITE_FAULT);
    for (const bool walked : {false, true})
    {
        for (const bool continued : {false, true})
        {
            auto task            = std::make_unique<NotesTask>(*operations);
            task->_taskId        = 0x7E57'B201'0000'0000ull + (walked ? 2u : 0u) + (continued ? 1u : 0u);
            task->_operation     = FILESYSTEM_COPY;
            task->_executionMode = FolderWindow::FileOperationState::ExecutionMode::PerItem;
            task->_flags         = static_cast<FileSystemFlags>((walked ? FILESYSTEM_FLAG_RECURSIVE : FILESYSTEM_FLAG_NONE) |
                                                                (continued ? FILESYSTEM_FLAG_CONTINUE_ON_ERROR : FILESYSTEM_FLAG_NONE));
            task->_sourcePaths   = {root / L"copied", root / L"skipped", root / L"failed", root / L"remaining"};
            task->InitializeSourceItemResultBuilders();
            const auto cleanup = wil::scope_exit([&]() noexcept
            {
                operations->DismissCompletedTask(task->_taskId);
                operations->DebugRemoveDiagnosticsForTask(task->_taskId);
            });
            const auto store   = [&](size_t index, Completion completion, Publication publication, HRESULT status) noexcept
            {
                task->MarkSourceItemMutationPossible(index);
                FileOperations::FileOperationItemResult item{};
                item.sourceIndex     = index;
                item.status          = status;
                item.completion      = completion;
                item.publication     = publication;
                item.finalSourcePath = task->_sourcePaths[index].native();
                if (walked && index == 0u)
                    item.walkedOutcomes = FileOperations::FileOperationWorkOutcomes{.completed = 4u};
                return task->StoreTypedItemResult(std::move(item));
            };
            if (! store(0u, Completion::Completed, Publication::Published, S_OK) || ! store(1u, Completion::Skipped, Publication::NotPublished, S_FALSE) ||
                ! store(2u, Completion::Failed, Publication::NotPublished, writeFailed) ||
                (continued && ! store(3u, Completion::Canceled, Publication::NotPublished, canceled)))
                return reject(L"could not record the stopped Copy receipts");

            task->_resultHr.store(task->FinalizeTypedItemResults(continued ? canceled : writeFailed), std::memory_order_release);
            const auto summary = operations->DebugRecordCompletedTaskForSelfTest(*task);
            const auto join    = [](std::wstring_view first, std::wstring_view second)
            { return FormatEmbeddedStringResource(nullptr, IDS_FMT_FILEOPS_TERMINAL_FACT_JOIN, first, second); };
            auto expected = FormatStringResource(nullptr, IDS_FMT_FILEOPS_RESULT_STOPPED_COPIED, 1ul, 4ul);
            if (walked || continued)
            {
                expected = join(LoadStringResource(nullptr, IDS_FILEOPS_RESULT_STOPPED),
                                FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_COPIED, walked ? 4ull : 1ull));
                expected = join(expected, FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_SKIPPED, 1ull));
                expected = join(expected, FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_FAILED, 1ull));
                if (! walked)
                    expected = join(expected, FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_REMAINING, 1ull));
            }
            operations->DismissCompletedTask(task->_taskId, true);
            const auto retained = FindNotesCompletedSummary(operations, task->_taskId);
            if (! retained || summary.resultHr != HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) || summary.quietUserChoice || summary.stoppedByUser ||
                summary.resultSummary != expected || summary.completedWorkItemCount != (walked ? 4u : 1u) || summary.skippedWorkItemCount != 1u ||
                summary.failedWorkItemCount != 1u || summary.indeterminateWorkItemCount != 0u)
                return reject(
                    std::format(L"stopped Copy result (walked={}, continued={}) was '{}', expected '{}'", walked, continued, summary.resultSummary, expected));
        }
    }

    Debug::Perf::Emit(L"FileOps.SelfTest.NotesSeverity",
                      L"replace=note+done+autodismiss;issues-hidden-then-shown;skip=quiet;locked-skip=quiet;failure=counted",
                      0u,
                      3u,
                      skipNotes,
                      S_OK);
    return true;
}

[[nodiscard]] bool RunNotesNativeCopyMetadataConsent(SelfTestState& state,
                                                     FolderWindow* folder,
                                                     FolderWindow::FileOperationState* operations,
                                                     const std::filesystem::path& root) noexcept
{
    using Action      = NotesTask::ConflictAction;
    using Answer      = NotesCaseScope::Answer;
    using Env         = RedSalamander::TestSupport::ScopedEnvironmentVariable;
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Notes Native Copy metadata consent: {}", reason));
        return false;
    };

    constexpr auto kUnsupportedPath = L"REDSALAMANDER_FILEOPS_LOCAL_COPY_METADATA_UNSUPPORTED_PATH";
    constexpr auto kUnsupportedMask = L"REDSALAMANDER_FILEOPS_LOCAL_COPY_METADATA_UNSUPPORTED_MASK";
    constexpr uint32_t zoneMask     = FILESYSTEM_METADATA_MOTW;
    constexpr uint32_t bothMasks    = FILESYSTEM_METADATA_MOTW | FILESYSTEM_METADATA_ALTERNATE_STREAMS;
    constexpr size_t markedCount    = 50u;
    constexpr std::string_view zone = "[ZoneTransfer]\r\nZoneId=3\r\n";
    constexpr std::string_view note = "An additional real source stream.";
    const auto source               = root / L"native-consent-source";
    const auto destination          = root / L"native-consent-destination";
    if (! RecreateEmptyDirectory(source) || ! RecreateEmptyDirectory(destination))
        return reject(L"could not create the owned source and destination folders");

    std::vector<std::filesystem::path> marked;
    marked.reserve(markedCount);
    for (size_t index = 0u; index < markedCount; ++index)
    {
        const auto file = source / std::format(L"marked-{:02}.bin", index);
        if (! WriteTestFile(file, 64u + index) || ! WriteNotesStream(file, L"Zone.Identifier", zone))
            return reject(L"could not seed all 50 real marked files");
        marked.push_back(file);
    }
    const auto wider = source / L"marked-and-named-stream.bin";
    if (! WriteTestFile(wider, 128u) || ! WriteNotesStream(wider, L"Zone.Identifier", zone) || ! WriteNotesStream(wider, L"note", note))
        return reject(L"could not seed the marked file with a second stream");

    const std::wstring mask = std::to_wstring(bothMasks);
    const Env unsupportedMask(kUnsupportedMask, mask);
    const Env unsupportedPath(kUnsupportedPath, destination.native());
    const Env forceActualLoss(L"REDSALAMANDER_FILEOPS_METADATA_FAIL_MASK", mask);
    NotesCaseScope scope(state, folder, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;

    const auto summaryFor = [&](uint64_t id) { return id != 0u ? FindNotesCompletedSummary(operations, id) : std::nullopt; };
    const auto missing    = [](const std::filesystem::path& file) noexcept
    {
        if (GetFileAttributesW(file.c_str()) != INVALID_FILE_ATTRIBUTES)
            return false;
        const DWORD error = GetLastError();
        return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND;
    };
    const auto isCopyConsent = [](const NotesTask::ConflictPromptState& prompt) noexcept
    {
        return prompt.bucket == NotesTask::ConflictBucket::MetadataLoss && prompt.deferredConsent && prompt.defaultAction == Action::Cancel &&
               prompt.actionCount == 3u && PromptHasAction(prompt, Action::Proceed) && PromptHasAction(prompt, Action::Skip) &&
               PromptHasAction(prompt, Action::Cancel);
    };
    const auto absentBeforeConsent =
        [&](const NotesTask::ConflictPromptState& prompt, const std::filesystem::path& from, const std::filesystem::path& to) noexcept
    {
        const auto sourceLeaf = std::filesystem::path(prompt.sourcePath).filename();
        return sourceLeaf == from.filename() && std::filesystem::path(prompt.destinationPath).filename() == to.filename() && missing(to);
    };

    // The Native walker may list either shape first. Its first Apply to all must still prompt
    // for the other exact mask, and all later files of either approved mask can continue.
    bool sawMarkOnly              = false;
    bool sawWider                 = false;
    const auto publishedDirectory = destination / source.filename();
    const auto batch              = summaryFor(scope.RunCopyWithDecisions(source,
                                                                          destination,
                                                                          2u,
                                                                          [&](const NotesTask::ConflictPromptState& prompt) noexcept -> std::optional<Answer>
    {
        if (! isCopyConsent(prompt) || ! prompt.applyToAllEligible)
            return std::nullopt;
        const auto leaf     = std::filesystem::path(prompt.sourcePath).filename();
        const uint32_t loss = prompt.decisionScope.metadataLossMask;
        if (loss == zoneMask && ! sawMarkOnly && std::ranges::any_of(marked, [&](const auto& file) { return file.filename() == leaf; }) &&
            absentBeforeConsent(prompt, source / leaf, publishedDirectory / leaf))
            sawMarkOnly = true;
        else if (loss == bothMasks && ! sawWider && absentBeforeConsent(prompt, wider, publishedDirectory / wider.filename()))
            sawWider = true;
        else
            return std::nullopt;
        return Answer{.action = Action::Proceed, .applyToAll = true};
    }));
    if (! batch || ! sawMarkOnly || ! sawWider)
        return reject(L"the 51-file Native Copy did not ask exactly once for each loss mask");
    if (batch->resultHr != S_OK || batch->verifiedItemCount != 0u || batch->warningCount != 0u || batch->errorCount != 0u ||
        CountNotesDiagnostics(*batch, L"metadata.motw.lost", NotesSeverity::Info) != 1u ||
        CountNotesDiagnostics(*batch, L"metadata.alternateStreams.lost", NotesSeverity::Info) != 1u)
        return reject(std::format(L"accepted Native loss must be informational [{}]", DescribeNotesDiagnostics(*batch)));
    const auto verifyPublished = [&](const std::filesystem::path& file) noexcept
    {
        const auto copy = publishedDirectory / file.filename();
        return FilesEqualBytes(file, copy) && ReadNotesStream(file, L"Zone.Identifier") == zone && ! ReadNotesStream(copy, L"Zone.Identifier").has_value() &&
               ! ReadNotesStream(copy, L"note").has_value();
    };
    if (! std::ranges::all_of(marked, verifyPublished) || ! verifyPublished(wider) || ReadNotesStream(wider, L"note") != note)
        return reject(L"the Native batch changed source streams or published unexpected bytes or streams");

    const auto mixedSource      = root / L"native-mixed-source";
    const auto mixedDestination = root / L"native-mixed-destination";
    const auto approved         = mixedSource / L"known.bin";
    const auto unexpected       = mixedSource / L"unexpected.bin";
    const auto mixedTarget      = mixedDestination / mixedSource.filename();
    const auto approvedTarget   = mixedTarget / approved.filename();
    if (! RecreateEmptyDirectory(mixedSource) || ! RecreateEmptyDirectory(mixedDestination) || ! WriteTestFile(approved, 32u) ||
        ! WriteNotesStream(approved, L"Zone.Identifier", zone) || ! WriteTestFile(unexpected, 48u) ||
        ! WriteNotesStream(unexpected, L"Zone.Identifier", zone) || SetEnvironmentVariableW(kUnsupportedPath, approvedTarget.c_str()) == FALSE)
        return reject(L"could not seed the same-kind accepted and unexpected loss fixture");
    const auto mixed = summaryFor(scope.RunCopyWithDecisions(mixedSource,
                                                             mixedDestination,
                                                             1u,
                                                             [&](const NotesTask::ConflictPromptState& prompt) noexcept -> std::optional<Answer>
    {
        if (isCopyConsent(prompt) && prompt.decisionScope.metadataLossMask == zoneMask && absentBeforeConsent(prompt, approved, approvedTarget))
            return Answer{.action = Action::Proceed};
        return std::nullopt;
    }));
    if (! mixed || mixed->resultHr != S_OK || mixed->warningCount == 0u || mixed->errorCount != 0u ||
        CountNotesDiagnostics(*mixed, L"metadata.motw.lost", NotesSeverity::Warning) != 1u ||
        CountNotesDiagnostics(*mixed, L"metadata.motw.lost", NotesSeverity::Info) != 0u)
        return reject(L"a known MOTW loss hid the unexpected loss in the same Native folder Copy");
    for (const auto& file : {approved, unexpected})
    {
        const auto copy = mixedTarget / file.filename();
        if (! FilesEqualBytes(file, copy) || ReadNotesStream(file, L"Zone.Identifier") != zone || ReadNotesStream(copy, L"Zone.Identifier").has_value())
            return reject(L"the mixed Native Copy did not leave the intended file bodies and source streams");
    }

    constexpr std::string_view refusalBody = "The source bytes must survive either refusal.";
    const auto refusalSource               = root / L"native-refusal-source";
    const auto refusalFile                 = refusalSource / L"marked.bin";
    const auto localIo                     = state.fsLocal.try_query<IFileSystemIO>();
    if (! localIo || ! RecreateEmptyDirectory(refusalSource) || ! WriteFileTextFsIo(localIo, refusalFile, refusalBody) ||
        ! WriteNotesStream(refusalFile, L"Zone.Identifier", zone))
        return reject(L"could not seed the single-file refusal fixture");
    for (const Action decision : {Action::Skip, Action::Cancel})
    {
        const auto target = root / (decision == Action::Skip ? L"native-skip" : L"native-cancel");
        const auto output = target / refusalSource.filename() / refusalFile.filename();
        if (! RecreateEmptyDirectory(target) || SetEnvironmentVariableW(kUnsupportedPath, target.c_str()) == FALSE)
            return reject(L"could not prepare an owned refusal destination");
        const auto refused     = summaryFor(scope.RunCopyWithDecisions(refusalSource,
                                                                       target,
                                                                       1u,
                                                                       [&](const NotesTask::ConflictPromptState& prompt) noexcept -> std::optional<Answer>
        {
            if (isCopyConsent(prompt) && prompt.decisionScope.metadataLossMask == zoneMask && absentBeforeConsent(prompt, refusalFile, output))
                return Answer{.action = decision};
            return std::nullopt;
        }));
        const HRESULT expected = decision == Action::Skip ? S_FALSE : HRESULT_FROM_WIN32(ERROR_CANCELLED);
        std::string sourceBytes;
        if (! refused || refused->resultHr != expected || refused->warningCount != 0u || refused->errorCount != 0u || ! missing(output) ||
            ReadNotesStream(refusalFile, L"Zone.Identifier") != zone || ! ReadFileTextFsIo(localIo, refusalFile, sourceBytes) || sourceBytes != refusalBody)
            return reject(L"declining Native metadata loss published a leaf, changed its source, or reported an unexpected result");
    }
    const auto copiedSibling              = refusalSource / L"copied.bin";
    constexpr std::string_view copiedBody = "An independent sibling must still be copied.";
    if (! WriteFileTextFsIo(localIo, copiedSibling, copiedBody))
        return reject(L"could not seed the completed sibling for the Native Skip fixture");

    for (const bool failSibling : {false, true})
    {
        const auto target        = root / (failSibling ? L"native-skip-and-failure" : L"native-skip-with-completed-copy");
        const auto outputFolder  = target / refusalSource.filename();
        const auto refusedOutput = outputFolder / refusalFile.filename();
        const auto failedSibling = refusalSource / L"failed.bin";
        const auto failedOutput  = outputFolder / failedSibling.filename();
        std::optional<Env> failCopy;
        constexpr std::string_view failedBody = "The failed original must also stay intact.";
        const auto flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | (failSibling ? FILESYSTEM_FLAG_CONTINUE_ON_ERROR : 0u));
        if (failSibling)
        {
            if (! WriteFileTextFsIo(localIo, failedSibling, failedBody))
                return reject(L"could not seed the independently failing native sibling");
            failCopy.emplace(L"REDSALAMANDER_FILEOPS_COPY_FAIL_SOURCE", failedSibling.native());
        }
        if (! RecreateEmptyDirectory(target) || SetEnvironmentVariableW(kUnsupportedPath, target.c_str()) == FALSE)
            return reject(L"could not prepare an owned mixed outcome destination");

        const auto result      = summaryFor(scope.RunCopyWithDecisions(refusalSource,
                                                                       target,
                                                                       1u,
                                                                       [&](const NotesTask::ConflictPromptState& prompt) noexcept -> std::optional<Answer>
        {
            if (isCopyConsent(prompt) && prompt.decisionScope.metadataLossMask == zoneMask && absentBeforeConsent(prompt, refusalFile, refusedOutput))
                return Answer{.action = Action::Skip};
            return std::nullopt;
        },
                                                                  flags));
        const HRESULT expected = failSibling ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : S_FALSE;
        std::string sourceBytes;
        std::string copiedBytes;
        std::string failedSourceBytes;
        if (! result || result->resultHr != expected || result->completedWorkItemCount != 1u || result->skippedWorkItemCount != 1u ||
            result->failedWorkItemCount != (failSibling ? 1u : 0u) || result->quietUserChoice == failSibling ||
            ((result->warningCount + result->errorCount == 0u) == failSibling) || ! missing(refusedOutput) ||
            ReadNotesStream(refusalFile, L"Zone.Identifier") != zone || ! ReadFileTextFsIo(localIo, refusalFile, sourceBytes) || sourceBytes != refusalBody ||
            ! ReadFileTextFsIo(localIo, outputFolder / copiedSibling.filename(), copiedBytes) || copiedBytes != copiedBody ||
            (failSibling && (! missing(failedOutput) || ! ReadFileTextFsIo(localIo, failedSibling, failedSourceBytes) || failedSourceBytes != failedBody)))
        {
            return reject(std::format(L"Native copied, skipped and failed leaf outcomes disagreed with disk (expected failure={})", failSibling));
        }
    }

    const auto directoryFailureSource      = root / L"native-directory-failure-source";
    const auto directoryFailureTarget      = root / L"native-directory-failure-target";
    const auto directoryFailureOutput      = directoryFailureTarget / directoryFailureSource.filename();
    const auto blockedSubtree              = directoryFailureSource / L"blocked";
    const auto blocker                     = directoryFailureOutput / blockedSubtree.filename();
    const auto markedNextToFailure         = directoryFailureSource / refusalFile.filename();
    constexpr std::string_view blockerBody = "The occupied directory name must be preserved.";
    if (! RecreateEmptyDirectory(directoryFailureSource) || ! RecreateEmptyDirectory(directoryFailureOutput) || ! RecreateEmptyDirectory(blockedSubtree) ||
        ! WriteFileTextFsIo(localIo, blocker, blockerBody) || ! WriteFileTextFsIo(localIo, markedNextToFailure, refusalBody) ||
        ! WriteNotesStream(markedNextToFailure, L"Zone.Identifier", zone) || SetEnvironmentVariableW(kUnsupportedPath, directoryFailureTarget.c_str()) == FALSE)
        return reject(L"could not seed the selected-folder Copy with a blocked descendant directory");

    const auto directoryResult =
        summaryFor(scope.RunCopyWithDecisions(directoryFailureSource,
                                              directoryFailureTarget,
                                              1u,
                                              [&](const NotesTask::ConflictPromptState& prompt) noexcept -> std::optional<Answer>
    {
        if (isCopyConsent(prompt) && prompt.decisionScope.metadataLossMask == zoneMask &&
            absentBeforeConsent(prompt, markedNextToFailure, directoryFailureOutput / markedNextToFailure.filename()))
            return Answer{.action = Action::Skip};
        return std::nullopt;
    },
                                              static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR)));
    std::string blockerBytes;
    if (! directoryResult || directoryResult->resultHr != HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) || directoryResult->quietUserChoice ||
        directoryResult->warningCount + directoryResult->errorCount == 0u || ! missing(directoryFailureOutput / markedNextToFailure.filename()) ||
        ! ReadFileTextFsIo(localIo, blocker, blockerBytes) || blockerBytes != blockerBody || ReadNotesStream(markedNextToFailure, L"Zone.Identifier") != zone)
        return reject(L"a skipped file hid a pre-leaf Native directory failure or changed the existing destination");

    AppendLog(L"Notes Native Copy metadata consent: exact grants, warnings, both refusals, and distinct copied, skipped and failed leaf outcomes verified.");
    return true;
}

[[nodiscard]] bool RunNotesNativeCopyHydrationChecks(SelfTestState& state,
                                                     FolderWindow* folder,
                                                     FolderWindow::FileOperationState* operations,
                                                     const std::filesystem::path& root) noexcept
{
    using Action = NotesTask::ConflictAction;
    using Answer = NotesCaseScope::Answer;
    using Env    = RedSalamander::TestSupport::ScopedEnvironmentVariable;
    using RedSalamander::TestSupport::ReadEnvironmentValue;
    constexpr auto recallDataPath       = L"REDSALAMANDER_FILEOPS_NATIVE_COPY_RECALL_SOURCE";
    constexpr auto recallOpenPath       = L"REDSALAMANDER_FILEOPS_NATIVE_COPY_RECALL_OPEN_SOURCE";
    constexpr auto readOpenedMarker     = L"REDSALAMANDER_FILEOPS_NATIVE_COPY_RECALL_READ_OPENED";
    constexpr std::string_view incoming = "Source bytes that require a hydration decision.";
    constexpr std::string_view existing = "Existing destination bytes must survive Cancel.";
    constexpr std::string_view control  = "Independent sibling bytes.";
    constexpr std::string_view zone     = "[ZoneTransfer]\r\nZoneId=3\r\n";
    constexpr std::string_view tag      = "Original destination stream.";
    const auto io                       = state.fsLocal.try_query<IFileSystemIO>();
    if (! io)
        return false;

    const auto holds = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };
    struct Scenario
    {
        std::wstring_view name;
        bool proceed;
        bool replace;
        bool recallOnOpen = false;
        bool selectedFile = false;
    };
    constexpr std::array scenarios{Scenario{L"data-cancel", false, false},
                                   Scenario{L"data-download", true, false},
                                   Scenario{L"data-replace-cancel", false, true},
                                   Scenario{L"open-cancel", false, false, true},
                                   Scenario{L"open-download", true, false, true},
                                   Scenario{L"open-replace-cancel", false, true, true},
                                   Scenario{L"open-file-cancel", false, true, true, true},
                                   Scenario{L"open-file-download", true, true, true, true}};
    for (const Scenario scenario : scenarios)
    {
        const auto caseRoot        = root / L"native-hydration" / scenario.name;
        const auto sourceFolder    = caseRoot / L"incoming";
        const auto source          = sourceFolder / L"nested" / L"hydrate.bin";
        const auto sourceSibling   = source.parent_path() / L"ordinary.bin";
        const auto& selected       = scenario.selectedFile ? source : sourceFolder;
        const bool withSibling     = scenario.proceed && ! scenario.selectedFile;
        const auto destination     = caseRoot / L"outgoing";
        const auto outputDirectory = scenario.selectedFile ? destination : destination / sourceFolder.filename() / source.parent_path().filename();
        const auto output          = outputDirectory / source.filename();
        const auto outputSibling   = outputDirectory / sourceSibling.filename();
        // A selected file with an existing target stays Native. A folder replacement
        // below a nested directory also stays Native when direct-child collection is on.
        if (! RecreateEmptyDirectory(source.parent_path()) || ! RecreateEmptyDirectory(destination) || ! WriteFileTextFsIo(io, source, incoming) ||
            ! WriteNotesStream(source, L"Zone.Identifier", zone) || (withSibling && ! WriteFileTextFsIo(io, sourceSibling, control)) ||
            (scenario.replace &&
             (! RecreateEmptyDirectory(outputDirectory) || ! WriteFileTextFsIo(io, output, existing) || ! WriteNotesStream(output, L"note", tag))))
        {
            AppendLog(std::format(L"Notes Native Copy hydration {}: fixture setup failed.", scenario.name));
            return false;
        }

        const auto checkOutput = [&](bool afterCopy) noexcept
        {
            const bool expectHydrated = scenario.proceed && afterCopy;
            const bool expectFile     = scenario.replace || expectHydrated;
            bool sawFile              = false;
            bool sawSibling           = false;
            std::error_code ec;
            const bool directoryPresent = std::filesystem::exists(outputDirectory, ec);
            if (ec)
                return false;
            if (directoryPresent)
            {
                for (std::filesystem::directory_iterator entry(outputDirectory, ec), end; ! ec && entry != end; entry.increment(ec))
                {
                    if (entry->path().filename() == output.filename() && expectFile)
                        sawFile = holds(output, expectHydrated ? incoming : existing) &&
                                  (expectHydrated ? ReadNotesStream(output, L"Zone.Identifier") == zone && ! ReadNotesStream(output, L"note")
                                                  : ReadNotesStream(output, L"note") == tag && ! ReadNotesStream(output, L"Zone.Identifier"));
                    else if (entry->path().filename() == outputSibling.filename() && withSibling)
                        sawSibling = true;
                    else
                        return false; // No other entry, including an unpublished stage, may exist.
                }
            }
            // The independently copied sibling can still be in flight when the question opens.
            return ! ec && sawFile == expectFile && (! afterCopy || ! withSibling || (sawSibling && holds(outputSibling, control)));
        };

        const Env recall(scenario.recallOnOpen ? recallOpenPath : recallDataPath, source.native());
        const Env unusedRecall(scenario.recallOnOpen ? recallDataPath : recallOpenPath, std::nullopt);
        const Env clearReadOpened(readOpenedMarker, std::nullopt);
        NotesCaseScope scope(state, folder, operations);
        EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;
        bool answeredReplacement                                  = false;
        bool answeredHydration                                    = false;
        bool openedBeforeAnswer                                   = false;
        const uint64_t taskId       = scope.RunCopyWithDecisions(selected,
                                                                 destination,
                                                                 scenario.replace ? 2u : 1u,
                                                                 [&](const NotesTask::ConflictPromptState& prompt) noexcept -> std::optional<Answer>
        {
            const auto marker  = ReadEnvironmentValue(readOpenedMarker);
            openedBeforeAnswer = openedBeforeAnswer || marker.error != ERROR_SUCCESS || marker.value.has_value();
            if (openedBeforeAnswer || prompt.sourcePath != source.native() || prompt.destinationPath != output.native() || ! checkOutput(false))
                return std::nullopt;
            if (scenario.replace && ! answeredReplacement && prompt.bucket == NotesTask::ConflictBucket::RegularFileExists && ! prompt.deferredConsent &&
                PromptHasAction(prompt, Action::Overwrite))
            {
                answeredReplacement = true;
                return Answer{.action = Action::Overwrite};
            }
            if (answeredHydration || scenario.replace != answeredReplacement || prompt.bucket != NotesTask::ConflictBucket::PlaceholderHydration ||
                ! prompt.deferredConsent || prompt.defaultAction != Action::Cancel || ! prompt.applyToAllEligible || prompt.applyToAllChecked ||
                prompt.actionCount != 2u || ! PromptHasAction(prompt, Action::Proceed) || ! PromptHasAction(prompt, Action::Cancel) ||
                prompt.decisionScope.metadataLossMask != 0u || ! prompt.factBytesKnown || prompt.factBytes != incoming.size())
                return std::nullopt;
            answeredHydration = true;
            return Answer{.action = scenario.proceed ? Action::Proceed : Action::Cancel};
        },
                                                           scenario.selectedFile ? FILESYSTEM_FLAG_NONE : FILESYSTEM_FLAG_RECURSIVE);
        const auto marker           = ReadEnvironmentValue(readOpenedMarker);
        const bool opened           = marker.value == L"1";
        const bool openingOk        = marker.error == ERROR_SUCCESS && (scenario.proceed ? opened : ! marker.value.has_value());
        const size_t expectedCopies = scenario.proceed ? (withSibling ? 2u : 1u) : 0u;
        const auto summary          = taskId != 0u ? FindNotesCompletedSummary(operations, taskId) : std::nullopt;
        const bool passed = answeredHydration && answeredReplacement == scenario.replace && ! openedBeforeAnswer && openingOk && summary &&
                            summary->resultHr == (scenario.proceed ? S_OK : HRESULT_FROM_WIN32(ERROR_CANCELLED)) &&
                            summary->completedWorkItemCount == expectedCopies && summary->skippedWorkItemCount == 0u && summary->warningCount == 0u &&
                            summary->errorCount == 0u && state.completedTasks.at(taskId).bridgeStageCreateCount == 0u &&
                            CountNotesDiagnostics(*summary, L"metadata.motw.lost", NotesSeverity::Info) == 0u &&
                            CountNotesDiagnostics(*summary, L"metadata.alternateStreams.lost", NotesSeverity::Info) == 0u && checkOutput(true) &&
                            holds(source, incoming) && ReadNotesStream(source, L"Zone.Identifier") == zone && (! withSibling || holds(sourceSibling, control));
        AppendLog(std::format(L"Notes Native Copy hydration {}: overwrite={}, hydration={}, opened before answer={}, read marker='{}', copied={}, "
                              L"status=0x{:08X}, passed={}.",
                              scenario.name,
                              answeredReplacement,
                              answeredHydration,
                              openedBeforeAnswer,
                              marker.value.value_or(L"<unset>"),
                              summary ? summary->completedWorkItemCount : 0u,
                              static_cast<unsigned long>(summary ? summary->resultHr : E_PENDING),
                              passed));
        if (! passed)
            return false;
    }
    return true;
}

// R5.4/R5.5 and S1b (R5.9): inherited permissions are one Information note per task on both Copy
// routes, a protected source DACL replaced by inheritance is a Warning on both, the native route
// reports metadata it could not keep, and an Overwrite keeps named streams and MOTW.
namespace
{
constexpr std::string_view kNotesEaName = "REDSALAMANDER.NOTES";
constexpr std::array<uint8_t, 5u> kNotesEaValue{0x19u, 0x00u, 0xE2u, 0x42u, 0xFFu};
constexpr size_t kNotesBackupHeaderBytes = offsetof(WIN32_STREAM_ID, cStreamName);
constexpr size_t kNotesEaHeaderBytes     = 8u;

[[nodiscard]] bool WriteNotesUserEa(const std::filesystem::path& path) noexcept
{
    wil::unique_hfile file(CreateFileW(MakeExtendedPathForSelfTest(path).c_str(),
                                       GENERIC_WRITE,
                                       FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                       nullptr,
                                       OPEN_EXISTING,
                                       FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT,
                                       nullptr));
    if (! file)
        return false;

    constexpr size_t valueOffset  = kNotesEaHeaderBytes + kNotesEaName.size() + 1u;
    constexpr uint16_t valueBytes = static_cast<uint16_t>(kNotesEaValue.size());
    std::array<BYTE, kNotesBackupHeaderBytes + valueOffset + valueBytes> bytes{};
    WIN32_STREAM_ID stream{};
    stream.dwStreamId    = BACKUP_EA_DATA;
    stream.Size.QuadPart = static_cast<LONGLONG>(valueOffset + valueBytes);
    std::memcpy(bytes.data(), &stream, kNotesBackupHeaderBytes);
    BYTE* const ea = bytes.data() + kNotesBackupHeaderBytes;
    ea[5u]         = static_cast<BYTE>(kNotesEaName.size());
    std::memcpy(ea + 6u, &valueBytes, sizeof(valueBytes));
    std::memcpy(ea + kNotesEaHeaderBytes, kNotesEaName.data(), kNotesEaName.size());
    std::memcpy(ea + valueOffset, kNotesEaValue.data(), kNotesEaValue.size());

    void* context      = nullptr;
    const auto release = wil::scope_exit([&]() noexcept
    {
        DWORD ignored = 0u;
        static_cast<void>(BackupWrite(file.get(), nullptr, 0u, &ignored, TRUE, FALSE, &context));
    });
    DWORD written      = 0u;
    return BackupWrite(file.get(), bytes.data(), static_cast<DWORD>(bytes.size()), &written, FALSE, FALSE, &context) != FALSE && written == bytes.size();
}

struct NotesEaReadback
{
    bool userValueMatches   = false;
    bool kernelPurgePresent = false;
};

[[nodiscard]] std::optional<NotesEaReadback> ReadNotesUserEa(const std::filesystem::path& path)
{
    wil::unique_hfile file(CreateFileW(MakeExtendedPathForSelfTest(path).c_str(),
                                       GENERIC_READ,
                                       FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                       nullptr,
                                       OPEN_EXISTING,
                                       FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT,
                                       nullptr));
    if (! file)
        return std::nullopt;

    void* context      = nullptr;
    const auto release = wil::scope_exit([&]() noexcept
    {
        DWORD ignored = 0u;
        static_cast<void>(BackupRead(file.get(), nullptr, 0u, &ignored, TRUE, FALSE, &context));
    });
    // The fixture owns a tiny file. Read its bounded backup wire image separately from the provider's EA filtering.
    std::vector<BYTE> bytes(64u * 1024u);
    size_t read = 0u;
    while (read < bytes.size())
    {
        DWORD count = 0u;
        if (! BackupRead(file.get(), bytes.data() + read, static_cast<DWORD>(bytes.size() - read), &count, FALSE, FALSE, &context))
            return std::nullopt;
        if (count == 0u)
            break;
        read += count;
    }
    if (read == bytes.size())
        return std::nullopt;

    NotesEaReadback result{};
    auto remaining = std::span<const BYTE>(bytes.data(), read);
    while (! remaining.empty())
    {
        if (remaining.size() < kNotesBackupHeaderBytes)
            return std::nullopt;
        WIN32_STREAM_ID stream{};
        std::memcpy(&stream, remaining.data(), kNotesBackupHeaderBytes);
        remaining = remaining.subspan(kNotesBackupHeaderBytes);
        if (stream.dwStreamNameSize > remaining.size())
            return std::nullopt;
        remaining = remaining.subspan(stream.dwStreamNameSize);
        if (stream.Size.QuadPart < 0 || static_cast<uint64_t>(stream.Size.QuadPart) > remaining.size())
            return std::nullopt;
        const auto size = static_cast<size_t>(stream.Size.QuadPart);
        if (stream.dwStreamId == BACKUP_EA_DATA)
        {
            auto entries = remaining.first(size);
            while (! entries.empty())
            {
                if (entries.size() < kNotesEaHeaderBytes + 1u)
                    return std::nullopt;
                uint32_t next       = 0u;
                uint16_t valueBytes = 0u;
                std::memcpy(&next, entries.data(), sizeof(next));
                std::memcpy(&valueBytes, entries.data() + 6u, sizeof(valueBytes));
                const size_t nameBytes   = entries[5u];
                const size_t valueOffset = kNotesEaHeaderBytes + nameBytes + 1u;
                const size_t stride      = next != 0u ? next : entries.size();
                if (stride > entries.size() || valueOffset + valueBytes > stride || entries[valueOffset - 1u] != 0u)
                    return std::nullopt;

                const std::string_view name(reinterpret_cast<const char*>(entries.data() + kNotesEaHeaderBytes), nameBytes);
                if (name == kNotesEaName)
                    result.userValueMatches = std::ranges::equal(entries.subspan(valueOffset, valueBytes), kNotesEaValue);
                if (name.starts_with("$KERNEL.PURGE.") || name.starts_with("$Kernel.Purge."))
                    result.kernelPurgePresent = true;
                entries = entries.subspan(stride);
            }
        }
        remaining = remaining.subspan(size);
    }
    return result;
}

[[nodiscard]] bool RunNotesUserEaRoundtrip(SelfTestState& state,
                                           NotesCaseScope& scope,
                                           FolderWindow::FileOperationState* operations,
                                           const std::filesystem::path& root)
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Notes NTFS user EA roundtrip: {}", reason));
        return false;
    };
    {
        wil::unique_hfile directory(CreateFileW(MakeExtendedPathForSelfTest(root).c_str(),
                                                FILE_READ_ATTRIBUTES,
                                                FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                nullptr,
                                                OPEN_EXISTING,
                                                FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT,
                                                nullptr));
        wchar_t filesystem[32]{};
        if (! directory ||
            ! GetVolumeInformationByHandleW(directory.get(), nullptr, 0u, nullptr, nullptr, nullptr, filesystem, static_cast<DWORD>(std::size(filesystem))))
            return reject(L"could not identify the owned fixture volume");
        if (CompareStringOrdinal(filesystem, -1, L"NTFS", -1, TRUE) != CSTR_EQUAL)
        {
            AppendLog(L"Notes NTFS user EA roundtrip: skipped on non-NTFS fixture volume");
            return true;
        }
    }

    const auto sourceFolder = root / L"ea-source";
    const auto source       = sourceFolder / L"user-ea.bin";
    if (! WriteTestFile(source, 128u) || ! WriteNotesUserEa(source))
        return reject(L"could not seed the owned user EA fixture");
    const auto original = ReadNotesUserEa(source);
    if (! original || ! original->userValueMatches)
        return reject(L"independent source backup read did not return the seeded EA name and value");

    auto& settings            = EnsureFileOperationsSettingsForSelfTest();
    const bool previousVerify = settings.verifyAfterCopy;
    const auto restoreVerify  = wil::scope_exit([&]() noexcept { settings.verifyAfterCopy = previousVerify; });
    for (const bool verify : {false, true})
    {
        const std::wstring_view route = verify ? L"verified Bridge Copy" : L"native Copy";
        const auto destination        = root / (verify ? L"ea-bridge" : L"ea-native");
        if (! RecreateEmptyDirectory(destination))
            return reject(std::format(L"could not create the {} destination", route));
        settings.verifyAfterCopy = verify;
        // A selected folder cannot take the independent new-file Bridge path with Verify off.
        const uint64_t taskId = scope.RunCopyWithDecisions(
            verify ? source : sourceFolder, destination, 0u, [](const auto&) noexcept -> std::optional<NotesCaseScope::Answer> { return std::nullopt; });
        const auto summary                  = taskId != 0u ? FindNotesCompletedSummary(operations, taskId) : std::nullopt;
        const uint64_t expectedBridgeStages = verify ? 1u : 0u;
        if (! summary || summary->resultHr != S_OK || summary->warningCount != 0u || summary->errorCount != 0u ||
            summary->verifiedItemCount != expectedBridgeStages || state.completedTasks.at(taskId).bridgeStageCreateCount != expectedBridgeStages)
            return reject(std::format(L"{} did not complete cleanly on its expected route without questions", route));

        const auto publishedFolder = verify ? destination : destination / sourceFolder.filename();
        const auto target          = publishedFolder / source.filename();
        const auto copied          = ReadNotesUserEa(target);
        if (! copied || ! copied->userValueMatches || ! FilesEqualBytes(source, target))
            return reject(std::format(L"{} lost the seeded EA name or value, or changed the file bytes", route));
    }
    AppendLog(std::format(
        L"Notes NTFS user EA roundtrip: native and verified Bridge Copy preserved the exact EA and file bytes; source kernel purge cache observed={}",
        original->kernelPurgePresent));
    return true;
}
} // namespace

[[nodiscard]] bool RunFileOpsNotesMetadataChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Notes metadata: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path root = state.tempRoot / L"notes-metadata";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot                    = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    constexpr std::wstring_view kFailMaskEnv = L"REDSALAMANDER_FILEOPS_METADATA_FAIL_MASK";
    const auto clearFailMask                 = wil::scope_exit([&]() noexcept { static_cast<void>(SetEnvironmentVariableW(kFailMaskEnv.data(), nullptr)); });
    NotesCaseScope scope(state, folder, operations);
    auto& settings = EnsureFileOperationsSettingsForSelfTest();

    // Three plain files in an ordinary folder; each route copies them into its own folder whose
    // inheritable Guests ACE the sources lack.
    const auto sourceDir = root / L"inherit-src";
    std::vector<std::filesystem::path> sources;
    for (const wchar_t* leaf : {L"one.bin", L"two.bin", L"three.bin"})
    {
        sources.push_back(sourceDir / leaf);
        if (! WriteTestFile(sources.back(), 4096u))
            return reject(L"inheritance source fixture unavailable");
    }
    struct RouteCase final
    {
        const wchar_t* name;
        bool verify;
    };
    constexpr std::array<RouteCase, 2> routes{{{L"native", false}, {L"bridge", true}}};
    for (const RouteCase& route : routes)
    {
        const auto destination = root / std::format(L"inherit-dst-{}", route.name);
        if (! RecreateEmptyDirectory(destination) || ! AddInheritableGuestsReadForNotes(destination))
            return reject(std::format(L"{} inheritable destination fixture unavailable", route.name));
        settings.verifyAfterCopy = route.verify;
        // A selected folder cannot take the independent new-file Bridge path with Verify off.
        const uint64_t taskId = scope.RunCopy(route.verify ? sources : std::vector<std::filesystem::path>{sourceDir}, destination);
        const auto summary    = taskId != 0u ? FindNotesCompletedSummary(operations, taskId) : std::nullopt;
        if (! summary.has_value())
            return reject(std::format(L"{} inherited-ACL Copy did not complete", route.name));
        const auto publishedFolder = route.verify ? destination : destination / sourceDir.filename();
        const auto bridgeStages    = state.completedTasks.at(taskId).bridgeStageCreateCount;
        const bool sameBytes =
            std::ranges::all_of(sources, [&](const auto& source) noexcept { return FilesEqualBytes(source, publishedFolder / source.filename()); });
        const auto inherited = std::ranges::find_if(summary->issueDiagnostics, [](const NotesDiagnostic& issue) noexcept {
            return issue.category == L"metadata.security.inherited" && issue.severity == NotesSeverity::Info;
        });
        const auto* count    = inherited != summary->issueDiagnostics.end() ? std::get_if<unsigned long>(&inherited->userText.argument) : nullptr;
        if (summary->resultHr != S_OK || summary->warningCount != 0u || summary->errorCount != 0u ||
            CountNotesDiagnostics(summary.value(), L"metadata.security.inherited", NotesSeverity::Info) != 1u || count == nullptr || *count != 3u ||
            inherited->userText.messageId != IDS_FMT_FILEOPS_NOTE_PERMISSIONS_INHERITED || HasNotesProblemDiagnostic(summary.value(), L"metadata.") ||
            summary->verifiedItemCount != (route.verify ? sources.size() : 0u) || bridgeStages != (route.verify ? sources.size() : 0u) || ! sameBytes)
            return reject(std::format(L"{} route did not record exactly one inherited-permissions note for 3 copies: hr=0x{:08X} warnings={} "
                                      L"errors={} verified={} diagnostics=[{}]",
                                      route.name,
                                      static_cast<unsigned long>(summary->resultHr),
                                      summary->warningCount,
                                      summary->errorCount,
                                      summary->verifiedItemCount,
                                      DescribeNotesDiagnostics(summary.value())));
    }

    // A source whose DACL was protected lands on an inheriting destination: a Warning on both routes.
    const auto protectedSource = root / L"protected-src" / L"private.bin";
    if (! WriteTestFile(protectedSource, 2048u) || ! ProtectDaclForNotes(protectedSource))
        return reject(L"protected-DACL source fixture unavailable");
    for (const RouteCase& route : routes)
    {
        const auto destination = root / std::format(L"protected-dst-{}", route.name);
        if (! RecreateEmptyDirectory(destination))
            return reject(std::format(L"{} protected destination fixture unavailable", route.name));
        settings.verifyAfterCopy = route.verify;
        const auto sourceFolder  = protectedSource.parent_path();
        const uint64_t taskId    = scope.RunCopy({route.verify ? protectedSource : sourceFolder}, destination);
        const auto summary       = taskId != 0u ? FindNotesCompletedSummary(operations, taskId) : std::nullopt;
        if (! summary.has_value())
            return reject(std::format(L"{} protected-DACL Copy did not complete", route.name));
        const auto publishedFolder = route.verify ? destination : destination / sourceFolder.filename();
        const auto bridgeStages    = state.completedTasks.at(taskId).bridgeStageCreateCount;
        const bool replacedWarning = std::ranges::any_of(summary->issueDiagnostics,
                                                         [](const NotesDiagnostic& issue) noexcept
        {
            return issue.category == L"metadata.security.changed" && issue.severity == NotesSeverity::Warning &&
                   issue.userText.messageId == IDS_FILEOPS_NOTE_METADATA_SECURITY_REPLACED;
        });
        if (FAILED(summary->resultHr) || summary->warningCount == 0u || ! replacedWarning ||
            CountNotesDiagnostics(summary.value(), L"metadata.security.inherited", NotesSeverity::Info) != 0u || bridgeStages != (route.verify ? 1u : 0u) ||
            ! FilesEqualBytes(protectedSource, publishedFolder / protectedSource.filename()))
            return reject(std::format(L"{} route did not warn that a protected DACL was replaced: hr=0x{:08X} warnings={} diagnostics=[{}]",
                                      route.name,
                                      static_cast<unsigned long>(summary->resultHr),
                                      summary->warningCount,
                                      DescribeNotesDiagnostics(summary.value())));
    }
    settings.verifyAfterCopy = false;

    if (! RunNotesUserEaRoundtrip(state, scope, operations, root))
        return false;

    // S1b: native loss is a warning. A verified Bridge Copy asks before publishing the loss.
    constexpr std::string_view kMotw   = "[ZoneTransfer]\r\nZoneId=3\r\n";
    constexpr std::string_view kStream = "named stream payload";
    const auto streamSource            = root / L"streams-src" / L"downloaded.bin";
    if (! WriteTestFile(streamSource, 4096u) || ! WriteNotesStream(streamSource, L"Zone.Identifier", kMotw) ||
        ! WriteNotesStream(streamSource, L"note", kStream))
        return reject(L"stream source fixture unavailable");
    {
        const auto nativeDestination = root / L"streams-lost-native";
        const auto bridgeDestination = root / L"streams-lost-bridge";
        const auto streamFolder      = streamSource.parent_path();
        const std::wstring mask      = std::format(L"0x{:X}", static_cast<uint32_t>(FILESYSTEM_METADATA_MOTW | FILESYSTEM_METADATA_ALTERNATE_STREAMS));
        if (! RecreateEmptyDirectory(nativeDestination) || ! RecreateEmptyDirectory(bridgeDestination) ||
            SetEnvironmentVariableW(kFailMaskEnv.data(), mask.c_str()) == FALSE)
            return reject(L"metadata loss fixtures unavailable");

        // A selected folder cannot take the independent new-file Bridge route.
        const uint64_t nativeTaskId = scope.RunCopy({streamFolder}, nativeDestination);
        const auto nativeSummary    = nativeTaskId != 0u ? FindNotesCompletedSummary(operations, nativeTaskId) : std::nullopt;
        if (! nativeSummary)
            return reject(L"native loss Copy did not complete");
        const auto nativeFile = nativeDestination / streamFolder.filename() / streamSource.filename();
        if (nativeSummary->resultHr != S_OK || nativeSummary->warningCount == 0u ||
            CountNotesDiagnostics(*nativeSummary, L"metadata.motw.lost", NotesSeverity::Warning) != 1u ||
            CountNotesDiagnostics(*nativeSummary, L"metadata.alternateStreams.lost", NotesSeverity::Warning) != 1u ||
            ! FilesEqualBytes(streamSource, nativeFile) || ReadNotesStream(nativeFile, L"Zone.Identifier").has_value() ||
            ReadNotesStream(nativeFile, L"note").has_value())
            return reject(std::format(L"native Copy did not disclose MOTW and stream loss: hr=0x{:08X} warnings={} diagnostics=[{}]",
                                      static_cast<unsigned long>(nativeSummary->resultHr),
                                      nativeSummary->warningCount,
                                      DescribeNotesDiagnostics(*nativeSummary)));

        settings.verifyAfterCopy    = true;
        const uint64_t bridgeTaskId = scope.RunCopy(
            {streamSource}, bridgeDestination, NotesTask::ConflictAction::Proceed, FILESYSTEM_FLAG_RECURSIVE, NotesTask::ConflictBucket::MetadataLoss);
        const auto bridgeSummary = bridgeTaskId != 0u ? FindNotesCompletedSummary(operations, bridgeTaskId) : std::nullopt;
        if (! bridgeSummary)
            return reject(L"the verified Copy did not complete after the metadata consent");
        const auto bridgeFile = bridgeDestination / streamSource.filename();
        if (bridgeSummary->resultHr != S_OK || bridgeSummary->verifiedItemCount != 1u || bridgeSummary->warningCount != 0u || bridgeSummary->errorCount != 0u ||
            CountNotesDiagnostics(*bridgeSummary, L"metadata.motw.lost", NotesSeverity::Info) != 1u ||
            CountNotesDiagnostics(*bridgeSummary, L"metadata.alternateStreams.lost", NotesSeverity::Info) != 1u ||
            ! FilesEqualBytes(streamSource, bridgeFile) || ReadNotesStream(bridgeFile, L"Zone.Identifier").has_value() ||
            ReadNotesStream(bridgeFile, L"note").has_value() || ReadNotesStream(streamSource, L"Zone.Identifier") != kMotw ||
            ReadNotesStream(streamSource, L"note") != kStream)
            return reject(std::format(L"verified Copy did not record accepted metadata loss as information: hr=0x{:08X} warnings={} diagnostics=[{}]",
                                      static_cast<unsigned long>(bridgeSummary->resultHr),
                                      bridgeSummary->warningCount,
                                      DescribeNotesDiagnostics(*bridgeSummary)));

        settings.verifyAfterCopy = false;
        static_cast<void>(SetEnvironmentVariableW(kFailMaskEnv.data(), nullptr));
    }

    if (! RunNotesNativeCopyMetadataConsent(state, folder, operations, root))
        return false;
    if (! RunNotesNativeCopyHydrationChecks(state, folder, operations, root))
        return false;

    // S1b: an Overwrite (staged route) keeps named streams and MOTW on NTFS.
    {
        const auto destination = root / L"streams-overwrite-dst";
        const auto target      = destination / streamSource.filename();
        if (! RecreateEmptyDirectory(destination) || ! WriteTestFile(target, 128u))
            return reject(L"Overwrite stream fixture unavailable");
        const uint64_t taskId = scope.RunCopy({streamSource}, destination, NotesTask::ConflictAction::Overwrite);
        const auto summary    = taskId != 0u ? FindNotesCompletedSummary(operations, taskId) : std::nullopt;
        if (! summary.has_value())
            return reject(L"Overwrite stream Copy did not complete");
        const auto motw   = ReadNotesStream(target, L"Zone.Identifier");
        const auto stream = ReadNotesStream(target, L"note");
        if (summary->resultHr != S_OK || summary->warningCount != 0u || ! motw.has_value() || motw.value() != kMotw || ! stream.has_value() ||
            stream.value() != kStream || ! FilesEqualBytes(streamSource, target) || HasNotesProblemDiagnostic(summary.value(), L"metadata."))
            return reject(std::format(L"Overwrite did not keep MOTW and named streams: hr=0x{:08X} warnings={} motw={} stream={} diagnostics=[{}]",
                                      static_cast<unsigned long>(summary->resultHr),
                                      summary->warningCount,
                                      motw.has_value(),
                                      stream.has_value(),
                                      DescribeNotesDiagnostics(summary.value())));
    }

    // Fail the second named stream after one has reached the real private stage.
    // The question must cover that partial class and any later discarded class.
    {
        using Action                           = NotesTask::ConflictAction;
        using Answer                           = NotesCaseScope::Answer;
        using Env                              = RedSalamander::TestSupport::ScopedEnvironmentVariable;
        constexpr auto kFailPath               = L"REDSALAMANDER_FILEOPS_METADATA_BACKUP_WRITE_FAIL_PATH";
        constexpr auto kFailFired              = L"REDSALAMANDER_FILEOPS_METADATA_BACKUP_WRITE_FAIL_FIRED";
        constexpr std::wstring_view firstName  = L"Alpha";
        constexpr std::wstring_view secondName = L"Beta";
        constexpr std::string_view firstBytes  = "First alternate stream.";
        constexpr std::string_view secondBytes = "Second alternate stream.";
        constexpr std::string_view sourceBody  = "Source content.";
        constexpr std::string_view targetBody  = "Existing destination content.";
        const auto source                      = root / L"streams-partial-src" / L"partial.bin";
        const auto destination                 = root / L"streams-partial-dst";
        const auto target                      = destination / source.filename();
        const auto localIo                     = state.fsLocal.try_query<IFileSystemIO>();
        if (! localIo || ! RecreateEmptyDirectory(source.parent_path()) || ! RecreateEmptyDirectory(destination) ||
            ! WriteFileTextFsIo(localIo, source, sourceBody) || ! WriteFileTextFsIo(localIo, target, targetBody) ||
            ! WriteNotesStream(source, firstName, firstBytes) || ! WriteNotesStream(source, secondName, secondBytes) ||
            ! WriteNotesStream(source, L"Zone.Identifier", kMotw) || ! WriteNotesStream(target, firstName, kStream))
            return reject(L"partial stream overwrite fixture unavailable");

        const Env failPath(kFailPath, source.native());
        const Env failFired(kFailFired, std::nullopt);
        NotesCaseScope partialScope(state, folder, operations);
        const auto originalDestinationIntact = [&]
        {
            std::string content;
            return ReadFileTextFsIo(localIo, target, content) && content == targetBody && ReadNotesStream(target, firstName) == kStream &&
                   ! ReadNotesStream(target, secondName).has_value() && ! ReadNotesStream(target, L"Zone.Identifier").has_value();
        };
        const auto decide = [&](const NotesTask::ConflictPromptState& prompt) -> std::optional<Answer>
        {
            if (prompt.sourcePath != source.native() || prompt.destinationPath != target.native() || ! originalDestinationIntact())
                return std::nullopt;
            if (prompt.bucket == NotesTask::ConflictBucket::RegularFileExists && ! prompt.deferredConsent && PromptHasAction(prompt, Action::Overwrite))
                return Answer{.action = Action::Overwrite};
            if (prompt.bucket != NotesTask::ConflictBucket::MetadataLoss || ! prompt.deferredConsent || prompt.defaultAction != Action::Cancel ||
                ! PromptHasAction(prompt, Action::Skip))
                return std::nullopt;

            std::filesystem::path stage;
            std::error_code ec;
            for (std::filesystem::directory_iterator item(destination, ec); ! ec && item != std::filesystem::directory_iterator{}; item.increment(ec))
            {
                if (item->path() == target)
                    continue;
                if (! stage.empty() || item->path().extension() != L".rs-tmp")
                    return std::nullopt;
                stage = item->path();
            }
            if (ec || stage.empty())
                return std::nullopt;
            const auto first  = ReadNotesStream(stage, firstName);
            const auto second = ReadNotesStream(stage, secondName);
            const auto motw   = ReadNotesStream(stage, L"Zone.Identifier");
            if (first.has_value() == second.has_value() || (first && first != firstBytes) || (second && second != secondBytes) || (motw && motw != kMotw))
                return std::nullopt;
            // BackupRead chooses the stream order. The independent stage read also checks
            // whether the MOTW record was copied before the failure or omitted after it.
            const uint32_t expectedLoss = FILESYSTEM_METADATA_ALTERNATE_STREAMS | (motw ? 0u : FILESYSTEM_METADATA_MOTW);
            return prompt.decisionScope.metadataLossMask == expectedLoss ? std::optional<Answer>(Answer{.action = Action::Skip}) : std::nullopt;
        };
        const uint64_t taskId = partialScope.RunCopyWithDecisions(source, destination, 2u, decide);
        const auto summary    = taskId != 0u ? FindNotesCompletedSummary(operations, taskId) : std::nullopt;
        const auto fired      = RedSalamander::TestSupport::ReadEnvironmentValue(kFailFired);
        std::error_code inventoryError;
        std::filesystem::directory_iterator remaining(destination, inventoryError);
        const bool onlyOriginal = ! inventoryError && remaining != std::filesystem::directory_iterator{} && remaining->path() == target &&
                                  remaining.increment(inventoryError) == std::filesystem::directory_iterator{} && ! inventoryError;
        std::string originalSource;
        if (! summary || summary->resultHr != S_FALSE || state.completedTasks.at(taskId).bridgeStageCreateCount != 0u || fired.error != ERROR_SUCCESS ||
            fired.value != L"1" || ! originalDestinationIntact() || ! onlyOriginal || ! ReadFileTextFsIo(localIo, source, originalSource) ||
            originalSource != sourceBody || ReadNotesStream(source, firstName) != firstBytes || ReadNotesStream(source, secondName) != secondBytes ||
            ReadNotesStream(source, L"Zone.Identifier") != kMotw)
            return reject(L"staged overwrite did not ask about partial metadata loss or preserve the source, destination and closed inventory after Skip");
        AppendLog(L"Notes Native Copy: partial named-stream loss reached staged consent and Skip preserved both originals.");
    }

    // S1b witness on a real destination that may not keep named streams (the registered SMB share):
    // every class is either kept or reported, never silently dropped.
    const std::wstring smbRootText = GetEnvVarTrimmed(L"REDSALAMANDER_SELFTEST_SMB_ROOT");
    size_t smbWitnessed            = 0u;
    if (smbRootText.empty())
    {
        AppendLog(L"Notes metadata: SMB witness skipped (path.smb.primary is not configured).");
    }
    else
    {
        const std::filesystem::path smbDestination = std::filesystem::path(smbRootText) / std::format(L"notes-metadata-{}", GetCurrentProcessId());
        const auto removeSmb                       = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(smbDestination)); });
        if (! RecreateEmptyDirectory(smbDestination))
            return reject(std::format(L"SMB destination '{}' unavailable", smbDestination.native()));
        const auto streamFolder = streamSource.parent_path();
        const uint64_t taskId   = scope.RunCopy({streamFolder}, smbDestination);
        const auto summary      = taskId != 0u ? FindNotesCompletedSummary(operations, taskId) : std::nullopt;
        if (! summary.has_value() || FAILED(summary->resultHr))
            return reject(
                std::format(L"native Copy to the SMB share failed: hr=0x{:08X}", summary.has_value() ? static_cast<unsigned long>(summary->resultHr) : 0ul));
        const auto target = smbDestination / streamFolder.filename() / streamSource.filename();
        for (const auto& [stream, category] : {std::pair{L"Zone.Identifier", L"metadata.motw.lost"}, std::pair{L"note", L"metadata.alternateStreams.lost"}})
        {
            const bool kept     = ReadNotesStream(target, stream).has_value();
            const bool reported = CountNotesDiagnostics(summary.value(), category, NotesSeverity::Warning) == 1u;
            if (kept == reported)
                return reject(std::format(L"SMB stream '{}' kept={} reported={}: a class must be kept or reported, diagnostics=[{}]",
                                          stream,
                                          kept,
                                          reported,
                                          DescribeNotesDiagnostics(summary.value())));
            AppendLog(std::format(L"Notes metadata: SMB stream '{}' {}.", stream, kept ? L"kept" : L"reported lost"));
        }
        smbWitnessed = 1u;
    }

    Debug::Perf::Emit(
        L"FileOps.SelfTest.NotesMetadata",
        L"inherited=one-note-per-task(native,bridge);protected=warning(native,bridge);native-loss=warning;bridge-accepted-loss=info;overwrite=streams-kept",
        0u,
        7u,
        smbWitnessed,
        S_OK);
    return true;
}
