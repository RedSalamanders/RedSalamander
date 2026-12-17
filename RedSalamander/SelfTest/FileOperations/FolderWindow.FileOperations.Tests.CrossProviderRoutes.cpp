// I35 S7 (Specs/Plans/Done/FileOperations_CopyMoveUxAndReliabilityReview_2026-10-11.md, section 11):
// cross-provider routes the provider-matrix lens found broken.
// XP-01: a new file copied to an MTP device publishes through the device writer (MTP has no object
//        binding, so the host has no owned stage of its own there).
// XP-04: requested verification never removes a destination's only publication route, whether or
//        not the confirmation is shown; a writer that proves its own digest is a verification route.
// XP-10: a source that reports no file sizes fails each file with its own Error, and the task names
//        that cause once as an Information note.
// XP-09: a Copy between two roots of one Local instance runs the provider's own CopyItem and
//        publishes the exact bytes.

namespace
{
constexpr auto kCrossProviderWait = std::chrono::seconds(30);

[[nodiscard]] std::optional<FolderWindow::FileOperationState::CompletedTaskSummary> FindCrossProviderSummary(FolderWindow::FileOperationState* operations,
                                                                                                             uint64_t taskId)
{
    std::vector<FolderWindow::FileOperationState::CompletedTaskSummary> summaries;
    operations->CollectCompletedTasks(summaries);
    const auto found = std::ranges::find_if(summaries, [taskId](const auto& summary) noexcept { return summary.taskId == taskId; });
    if (found == summaries.end())
        return std::nullopt;
    return *found;
}

[[nodiscard]] std::wstring DescribeCrossProviderDiagnostics(const FolderWindow::FileOperationState::CompletedTaskSummary& summary)
{
    std::wstring text;
    for (const auto& issue : summary.issueDiagnostics)
    {
        if (! text.empty())
            text += L"; ";
        text += std::format(L"{}:{}:0x{:08X}", issue.category, static_cast<unsigned int>(issue.severity), static_cast<unsigned long>(issue.status));
    }
    return text;
}

[[nodiscard]] std::vector<std::wstring> ListCrossProviderChildNames(IFileSystem* fs, std::wstring_view path)
{
    std::vector<std::wstring> names;
    wil::com_ptr<IFilesInformation> files;
    const std::wstring pathText(path);
    FileInfo* head = nullptr;
    if (! fs || FAILED(fs->ReadDirectoryInfo(pathText.c_str(), files.put())) || ! files || FAILED(files->GetBuffer(&head)) || head == nullptr)
        return names;
    for (FileInfo* entry = head; entry != nullptr;)
    {
        if (entry->FileNameSize >= sizeof(wchar_t))
        {
            std::wstring name(entry->FileName, entry->FileName + entry->FileNameSize / sizeof(wchar_t));
            if (name != L"." && name != L"..")
                names.push_back(std::move(name));
        }
        if (entry->NextEntryOffset == 0u)
            break;
        entry = reinterpret_cast<FileInfo*>(reinterpret_cast<unsigned char*>(entry) + entry->NextEntryOffset);
    }
    return names;
}

// Runs one admitted transfer from `source` to completion and returns its summary; the task is dismissed
// by the caller. A Local source runs from the left pane, any other source from the right one.
[[nodiscard]] std::optional<FolderWindow::FileOperationState::CompletedTaskSummary> RunCrossProviderTransferFrom(
    SelfTestState& state,
    FolderWindow::FileOperationState* operations,
    std::vector<uint64_t>& tasks,
    const wil::com_ptr<IFileSystem>& source,
    const wil::com_ptr<IFileSystem>& destination,
    std::vector<std::filesystem::path> sources,
    const std::filesystem::path& destinationFolder,
    bool requireConfirmation,
    FileSystemFlags flags             = FILESYSTEM_FLAG_RECURSIVE,
    FileSystemOperation operationType = FILESYSTEM_COPY)
{
    const bool localSource = source.get() == state.fsLocal.get();
    const auto admitted    = StartFileOperationAndGetId(operations,
                                                        operationType,
                                                        localSource ? FolderWindow::Pane::Left : FolderWindow::Pane::Right,
                                                        localSource ? FolderWindow::Pane::Right : FolderWindow::Pane::Left,
                                                        source,
                                                        std::move(sources),
                                                        destinationFolder,
                                                        flags,
                                                        false,
                                                        0u,
                                                        FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                        requireConfirmation,
                                                        destination);
    if (! admitted.has_value())
        return std::nullopt;
    const uint64_t taskId = admitted.value();
    tasks.push_back(taskId);
    const auto done = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        if (TryGetConflictPromptCopy(operations->FindTask(taskId)).has_value())
            return true; // an unexpected question: report it rather than wait for the timeout
        return state.completedTasks.contains(taskId) && operations->FindTask(taskId) == nullptr;
    },
        {.timeout = SelfTest::Scale(kCrossProviderWait), .operationName = L"cross-provider transfer completion"});
    if (const auto prompt = TryGetConflictPromptCopy(operations->FindTask(taskId)); prompt.has_value())
        AppendLog(std::format(L"Cross-provider transfer asked an unexpected question: bucket={} status=0x{:08X} source='{}'",
                              static_cast<unsigned int>(prompt->bucket),
                              static_cast<unsigned long>(prompt->status),
                              prompt->sourcePath));
    if (! done.conditionMet || ! state.completedTasks.contains(taskId))
        return std::nullopt;
    return FindCrossProviderSummary(operations, taskId);
}

[[nodiscard]] std::optional<FolderWindow::FileOperationState::CompletedTaskSummary> RunCrossProviderTransferAnsweringConflict(
    SelfTestState& state,
    FolderWindow::FileOperationState* operations,
    std::vector<uint64_t>& tasks,
    const wil::com_ptr<IFileSystem>& source,
    const wil::com_ptr<IFileSystem>& destination,
    std::vector<std::filesystem::path> sources,
    const std::filesystem::path& destinationFolder,
    FolderWindow::FileOperationState::Task::ConflictAction action,
    FileSystemOperation operationType                                                  = FILESYSTEM_COPY,
    uint64_t* maximumObservedProgress                                                  = nullptr,
    const std::function<bool()>& beforeDecision                                        = {},
    std::optional<FolderWindow::FileOperationState::Task::ConflictAction> secondAction = std::nullopt)
{
    const bool localSource = source.get() == state.fsLocal.get();
    const auto admitted    = StartFileOperationAndGetId(operations,
                                                        operationType,
                                                        localSource ? FolderWindow::Pane::Left : FolderWindow::Pane::Right,
                                                        localSource ? FolderWindow::Pane::Right : FolderWindow::Pane::Left,
                                                        source,
                                                        std::move(sources),
                                                        destinationFolder,
                                                        FILESYSTEM_FLAG_RECURSIVE,
                                                        false,
                                                        0u,
                                                        FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                        false,
                                                        destination);
    if (! admitted.has_value())
    {
        return std::nullopt;
    }
    const uint64_t taskId = admitted.value();
    tasks.push_back(taskId);
    std::optional<uint64_t> answeredGeneration;
    unsigned int answeredCount = 0u;
    const auto done            = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        FolderWindow::FileOperationState::Task* task = operations->FindTask(taskId);
        if (task && maximumObservedProgress)
        {
            std::scoped_lock lock(task->_progressMutex);
            *maximumObservedProgress = (std::max)(*maximumObservedProgress, task->_progressCompletedBytes);
        }
        if (const auto prompt = TryGetConflictPromptCopy(task); prompt.has_value())
        {
            if (answeredGeneration == prompt->generation)
                return false; // The worker has not yet retired the accepted generation.
            if (answeredCount > 1u || (answeredCount == 1u && ! secondAction.has_value()) || ! task ||
                (answeredCount == 0u && beforeDecision && ! beforeDecision()) ||
                ! task->SubmitConflictDecision(prompt->generation, answeredCount == 0u ? action : secondAction.value(), false))
            {
                AppendLog(L"Cross-provider direct-create conflict prompt could not be answered exactly once.");
                return true;
            }
            answeredGeneration = prompt->generation;
            ++answeredCount;
            return false;
        }
        return state.completedTasks.contains(taskId) && task == nullptr;
    },
        {.timeout = SelfTest::Scale(kCrossProviderWait), .operationName = L"cross-provider direct-create conflict resolution"});
    if (! done.conditionMet || ! state.completedTasks.contains(taskId) || answeredCount != (secondAction.has_value() ? 2u : 1u))
    {
        return std::nullopt;
    }
    return FindCrossProviderSummary(operations, taskId);
}

// Runs one admitted transfer from the Local provider; see RunCrossProviderTransferFrom.
[[nodiscard]] std::optional<FolderWindow::FileOperationState::CompletedTaskSummary> RunCrossProviderTransfer(SelfTestState& state,
                                                                                                             FolderWindow::FileOperationState* operations,
                                                                                                             std::vector<uint64_t>& tasks,
                                                                                                             const wil::com_ptr<IFileSystem>& destination,
                                                                                                             std::vector<std::filesystem::path> sources,
                                                                                                             const std::filesystem::path& destinationFolder,
                                                                                                             bool requireConfirmation,
                                                                                                             FileSystemFlags flags = FILESYSTEM_FLAG_RECURSIVE)
{
    return RunCrossProviderTransferFrom(
        state, operations, tasks, state.fsLocal, destination, std::move(sources), destinationFolder, requireConfirmation, flags);
}

class CrossProviderCaseScope final
{
public:
    CrossProviderCaseScope(SelfTestState& state, FolderWindow::FileOperationState* operations, bool* strictDrainSucceeded = nullptr) noexcept
        : _state(state),
          _operations(operations),
          _strictDrainSucceeded(strictDrainSucceeded)
    {
        _verify        = EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy;
        _autoDismiss   = operations->GetAutoDismissSuccess();
        _originalPopup = operations->GetPopupHwndForSelfTest();
        operations->SetAutoDismissSuccess(false);
    }
    CrossProviderCaseScope(const CrossProviderCaseScope&)            = delete;
    CrossProviderCaseScope& operator=(const CrossProviderCaseScope&) = delete;
    ~CrossProviderCaseScope()
    {
        const bool quiet = CancelOutstandingSelfTestOperations(_operations);
        if (_strictDrainSucceeded)
        {
            *_strictDrainSucceeded = quiet;
            if (! quiet)
            {
                // XP-01 holds a process-wide environment lease and plugin module. Keep both alive
                // until owned workers join even when normal bounded cancellation failed.
                AppendLog(L"XP-01 bounded cancellation failed; shutting down the owned File Operations state before releasing MTP.");
                _operations->Shutdown();
            }
        }
        for (const uint64_t taskId : tasks)
        {
            if (quiet)
            {
                _operations->DismissCompletedTask(taskId);
                _operations->DebugRemoveDiagnosticsForTask(taskId);
                _state.completedTasks.erase(taskId);
            }
        }
        EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = _verify;
        _operations->SetAutoDismissSuccess(_autoDismiss);
        static_cast<void>(_operations->DebugFlushPendingSettingsSaveForSelfTest(5'000u));
        if (quiet && ! _originalPopup && _operations->GetPopupHwndForSelfTest())
            _operations->DebugResetPopupForSelfTest();
    }

    std::vector<uint64_t> tasks;

private:
    SelfTestState& _state;
    FolderWindow::FileOperationState* _operations = nullptr;
    bool* _strictDrainSucceeded                   = nullptr;
    HWND _originalPopup                           = nullptr;
    bool _verify                                  = false;
    bool _autoDismiss                             = false;
};
} // namespace

[[nodiscard]] bool RunFileOpsCrossProviderMtpNewFileChecksIsolated(SelfTestState& state, bool& strictDrainSucceeded) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"XP-01 MTP new file: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    using CreateMtpForSelfTestFunc = HRESULT(__stdcall*)(REFIID, const FactoryOptions*, IHost*, const char*, void**) noexcept;
    wil::unique_hmodule module;
    FARPROC createAddress = nullptr;
    HRESULT hr            = SelfTest::LoadMtpPluginSelfTestExport("RedSalamanderMtpCreateForSelfTest", module, createAddress);
    if (FAILED(hr) || createAddress == nullptr)
        return reject(std::format(L"fake-MTP factory unavailable (0x{:08X})", static_cast<unsigned long>(hr)));
#pragma warning(push)
#pragma warning(disable : 4191) // The named self-test export fixes the typed factory ABI.
    const auto createMtp = reinterpret_cast<CreateMtpForSelfTestFunc>(createAddress);
#pragma warning(pop)
    FactoryOptions factoryOptions{};
    factoryOptions.debugLevel = DEBUG_LEVEL_NONE;
    wil::com_ptr<IFileSystem> mtp;
    hr = createMtp(__uuidof(IFileSystem), &factoryOptions, GetHostServices(), R"json({})json", mtp.put_void());
    wil::com_ptr<IInformations> mtpInfo;
    wil::com_ptr<IFileSystemInitialize> mtpInitialize;
    wil::com_ptr<IFileSystemIO> mtpIo;
    wil::com_ptr<IFileSystemDirectoryOperations> mtpDirectories;
    if (SUCCEEDED(hr) && mtp)
        hr = mtp->QueryInterface(IID_PPV_ARGS(mtpInfo.addressof()));
    if (SUCCEEDED(hr))
        hr = mtpInfo->SetConfiguration(R"json({"readOnly":false,"commandTimeoutMs":5000})json");
    if (SUCCEEDED(hr))
        hr = mtp->QueryInterface(IID_PPV_ARGS(mtpInitialize.addressof()));
    if (SUCCEEDED(hr))
        hr = mtpInitialize->Initialize(L"/", nullptr);
    if (SUCCEEDED(hr))
        hr = mtp->QueryInterface(IID_PPV_ARGS(mtpIo.addressof()));
    if (SUCCEEDED(hr))
        hr = mtp->QueryInterface(IID_PPV_ARGS(mtpDirectories.addressof()));
    if (FAILED(hr) || ! mtp || ! mtpIo || ! mtpDirectories)
        return reject(std::format(L"fake MTP could not be initialized (0x{:08X})", static_cast<unsigned long>(hr)));

    const std::filesystem::path root = state.tempRoot / L"xp01-mtp-new-file";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot             = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path file  = root / L"photo-copy.bin";
    const std::filesystem::path tree  = root / L"album";
    const std::filesystem::path child = tree / L"inner.bin";
    if (! WriteFilledTestFile(file, 65'537u, 0x5Au) || ! WriteFilledTestFile(child, 4'099u, 0x3Cu))
        return reject(L"local sources unavailable");
    constexpr std::wstring_view kMtpDestination = L"/Fake Phone/Internal Storage/xp01";
    if (FAILED(mtpDirectories->CreateDirectory(std::wstring(kMtpDestination).c_str())))
        return reject(L"fake-MTP destination folder could not be created");

    CrossProviderCaseScope scope(state, operations, &strictDrainSucceeded);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;
    const auto summary = RunCrossProviderTransfer(state, operations, scope.tasks, mtp, {file, tree}, std::filesystem::path(kMtpDestination), false);
    if (! summary.has_value())
        return reject(L"the Local to MTP Copy did not complete (or asked an unexpected question)");
    std::string fileBytes;
    std::string childBytes;
    std::string expectedFile;
    std::string expectedChild;
    const bool read             = ReadFileTextFsIo(mtpIo, std::filesystem::path(kMtpDestination) / L"photo-copy.bin", fileBytes) &&
                                  ReadFileTextFsIo(mtpIo, std::filesystem::path(kMtpDestination) / L"album" / L"inner.bin", childBytes) &&
                                  ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), file, expectedFile) &&
                                  ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), child, expectedChild);
    const auto destinationNames = ListCrossProviderChildNames(mtp.get(), kMtpDestination);
    const bool leftover         = std::ranges::any_of(destinationNames, [](const std::wstring& name) noexcept {
        return name.find(L".rs-mtp-") != std::wstring::npos || FileOperationArtifacts::HasPossibleArtifactName(name);
    });
    if (summary->resultHr != S_OK || summary->errorCount != 0u || ! read || fileBytes != expectedFile || childBytes != expectedChild || leftover ||
        std::ranges::any_of(summary->issueDiagnostics, [](const auto& issue) noexcept { return issue.category == L"bridge.stage.authorityUnavailable"; }))
        return reject(std::format(L"new files did not publish on the device: hr=0x{:08X} errors={} read={} leftover={} names={} diagnostics=[{}]",
                                  static_cast<unsigned long>(summary->resultHr),
                                  summary->errorCount,
                                  read,
                                  leftover,
                                  destinationNames.size(),
                                  DescribeCrossProviderDiagnostics(summary.value())));

    const auto createConfiguredMtp = [&](const std::string& fakeOptions,
                                         wil::com_ptr<IFileSystem>& configuredFs,
                                         wil::com_ptr<IFileSystemIO>& configuredIo,
                                         wil::com_ptr<IFileSystemDirectoryOperations>& configuredDirectories) noexcept -> HRESULT
    {
        HRESULT createHr = createMtp(__uuidof(IFileSystem), &factoryOptions, GetHostServices(), fakeOptions.c_str(), configuredFs.put_void());
        if (FAILED(createHr) || ! configuredFs)
        {
            return FAILED(createHr) ? createHr : E_UNEXPECTED;
        }
        wil::com_ptr<IInformations> configuredInfo;
        wil::com_ptr<IFileSystemInitialize> configuredInitialize;
        createHr = configuredFs->QueryInterface(IID_PPV_ARGS(configuredInfo.put()));
        if (SUCCEEDED(createHr))
        {
            createHr = configuredInfo->SetConfiguration(R"json({"readOnly":false,"commandTimeoutMs":5000})json");
        }
        if (SUCCEEDED(createHr))
        {
            createHr = configuredFs->QueryInterface(IID_PPV_ARGS(configuredInitialize.put()));
        }
        if (SUCCEEDED(createHr))
        {
            createHr = configuredInitialize->Initialize(L"/", nullptr);
        }
        if (SUCCEEDED(createHr))
        {
            createHr = configuredFs->QueryInterface(IID_PPV_ARGS(configuredIo.put()));
        }
        if (SUCCEEDED(createHr))
        {
            createHr = configuredFs->QueryInterface(IID_PPV_ARGS(configuredDirectories.put()));
        }
        return createHr;
    };
    const auto readWriteCallCount = [](IFileSystemIO* fileIo, std::wstring_view path) noexcept -> std::optional<uint64_t>
    {
        if (! fileIo)
        {
            return std::nullopt;
        }
        const std::wstring pathText(path);
        const char* properties = nullptr;
        if (FAILED(fileIo->GetItemProperties(pathText.c_str(), &properties)) || properties == nullptr)
        {
            return std::nullopt;
        }
        const std::string_view json(properties);
        const size_t key = json.find("\"writeFileCalls\":");
        if (key == std::string_view::npos)
        {
            return std::nullopt;
        }
        size_t valueStart = key + std::string_view("\"writeFileCalls\":").size();
        size_t valueEnd   = valueStart;
        while (valueEnd < json.size() && json[valueEnd] >= '0' && json[valueEnd] <= '9')
        {
            ++valueEnd;
        }
        if (valueStart == valueEnd)
        {
            return std::nullopt;
        }
        uint64_t result = 0u;
        for (size_t index = valueStart; index < valueEnd; ++index)
        {
            result = result * 10u + static_cast<uint64_t>(json[index] - '0');
        }
        return result;
    };

    // A copy-only MTP route uses a private writer payload, then one exclusive direct create.
    const std::filesystem::path retainedMoveSource = root / L"managed-move-source.bin";
    if (! WriteFilledTestFile(retainedMoveSource, 4'099u, 0x2Au))
    {
        return reject(L"managed Move source unavailable");
    }
    const std::filesystem::path retainedDestinationFolder = root / L"retained-destination";
    if (! RecreateEmptyDirectory(retainedDestinationFolder))
    {
        return reject(L"managed Move fixture folder unavailable");
    }
    wil::com_ptr<IFileSystem> moveMtp;
    wil::com_ptr<IFileSystemIO> moveMtpIo;
    wil::com_ptr<IFileSystemDirectoryOperations> moveMtpDirectories;
    hr = createConfiguredMtp("{}", moveMtp, moveMtpIo, moveMtpDirectories);
    if (FAILED(hr) || ! moveMtp || ! moveMtpIo || ! moveMtpDirectories || FAILED(moveMtpDirectories->CreateDirectory(std::wstring(kMtpDestination).c_str())))
    {
        return reject(L"managed Move fake MTP setup failed");
    }
    const auto moveSummary = RunCrossProviderTransferFrom(state,
                                                          operations,
                                                          scope.tasks,
                                                          state.fsLocal,
                                                          moveMtp,
                                                          {retainedMoveSource},
                                                          std::filesystem::path(kMtpDestination),
                                                          false,
                                                          FILESYSTEM_FLAG_RECURSIVE,
                                                          FILESYSTEM_MOVE);
    std::string retainedMoveBytes;
    std::string expectedMoveBytes;
    if (! moveSummary.has_value() || moveSummary->errorCount != 0u || moveSummary->publishedItemCount != 1u || moveSummary->retainedSourceCount != 1u ||
        ! std::filesystem::exists(retainedMoveSource) ||
        ! ReadFileTextFsIo(moveMtpIo, std::filesystem::path(kMtpDestination) / retainedMoveSource.filename(), retainedMoveBytes) ||
        ! ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), retainedMoveSource, expectedMoveBytes) || retainedMoveBytes != expectedMoveBytes)
    {
        return reject(L"managed Move through direct-final create must publish the copy and retain its source without exact publication proof");
    }

    // If another writer takes the new name after discovery, the direct exclusive create reports a
    // known no-commit conflict. Skip preserves that occupant; Overwrite re-enters the guarded PUID swap.
    const std::filesystem::path skipRaceSource      = root / L"appeared-skip.bin";
    const std::filesystem::path overwriteRaceSource = root / L"appeared-overwrite.bin";
    if (! WriteFilledTestFile(skipRaceSource, 2'048u, 0x31u) || ! WriteFilledTestFile(overwriteRaceSource, 2'049u, 0x32u))
    {
        return reject(L"appeared-occupant sources unavailable");
    }
    constexpr std::wstring_view kSkipRaceLeaf = L"appeared-skip.bin";
    wil::com_ptr<IFileSystem> skipRaceMtp;
    wil::com_ptr<IFileSystemIO> skipRaceIo;
    wil::com_ptr<IFileSystemDirectoryOperations> skipRaceDirectories;
    const std::string skipRaceOptions = R"json({"directCreateRaceOncePathContains":"appeared-skip.bin"})json";
    hr                                = createConfiguredMtp(skipRaceOptions, skipRaceMtp, skipRaceIo, skipRaceDirectories);
    if (FAILED(hr) || ! skipRaceDirectories || FAILED(skipRaceDirectories->CreateDirectory(std::wstring(kMtpDestination).c_str())))
    {
        return reject(L"appeared-occupant Skip fake MTP setup failed");
    }
    const auto skipRaceSummary = RunCrossProviderTransferAnsweringConflict(state,
                                                                           operations,
                                                                           scope.tasks,
                                                                           state.fsLocal,
                                                                           skipRaceMtp,
                                                                           {skipRaceSource},
                                                                           std::filesystem::path(kMtpDestination),
                                                                           FolderWindow::FileOperationState::Task::ConflictAction::Skip);
    std::string skipOccupant;
    const auto skipDestination     = std::filesystem::path(kMtpDestination) / kSkipRaceLeaf;
    const bool skipOccupantRead    = ReadFileTextFsIo(skipRaceIo, skipDestination, skipOccupant);
    const bool skipOccupantMatches = skipOccupantRead && skipOccupant == "concurrent occupant preserved";
    if (! skipRaceSummary.has_value() || skipRaceSummary->skippedItemCount != 1u || skipRaceSummary->errorCount != 0u || ! skipOccupantMatches)
    {
        AppendLog(std::format(
            L"XP-01 direct-create Skip witness: summary={} hr=0x{:08X} skipped={} errors={} occupantRead={} occupantBytes={} occupantMatches={} diagnostics={}",
            skipRaceSummary.has_value(),
            static_cast<unsigned long>(skipRaceSummary.has_value() ? skipRaceSummary->resultHr : E_PENDING),
            skipRaceSummary.has_value() ? skipRaceSummary->skippedItemCount : 0u,
            skipRaceSummary.has_value() ? skipRaceSummary->errorCount : 0u,
            skipOccupantRead,
            skipOccupant.size(),
            skipOccupantMatches,
            skipRaceSummary.has_value() ? DescribeCrossProviderDiagnostics(skipRaceSummary.value()) : std::wstring{}));
        return reject(L"direct-create collision Skip must preserve the appeared occupant and follow the ordinary conflict prompt");
    }

    wil::com_ptr<IFileSystem> overwriteRaceMtp;
    wil::com_ptr<IFileSystemIO> overwriteRaceIo;
    wil::com_ptr<IFileSystemDirectoryOperations> overwriteRaceDirectories;
    const std::string overwriteRaceOptions = R"json({"directCreateRaceOncePathContains":"appeared-overwrite.bin"})json";
    hr                                     = createConfiguredMtp(overwriteRaceOptions, overwriteRaceMtp, overwriteRaceIo, overwriteRaceDirectories);
    if (FAILED(hr) || ! overwriteRaceDirectories || FAILED(overwriteRaceDirectories->CreateDirectory(std::wstring(kMtpDestination).c_str())))
    {
        return reject(L"appeared-occupant Overwrite fake MTP setup failed");
    }
    const auto overwriteRaceSummary = RunCrossProviderTransferAnsweringConflict(state,
                                                                                operations,
                                                                                scope.tasks,
                                                                                state.fsLocal,
                                                                                overwriteRaceMtp,
                                                                                {overwriteRaceSource},
                                                                                std::filesystem::path(kMtpDestination),
                                                                                FolderWindow::FileOperationState::Task::ConflictAction::Overwrite);
    std::string overwriteRaceBytes;
    std::string overwriteExpected;
    if (! overwriteRaceSummary.has_value() || overwriteRaceSummary->resultHr != S_OK || overwriteRaceSummary->errorCount != 0u ||
        ! ReadFileTextFsIo(overwriteRaceIo, std::filesystem::path(kMtpDestination) / L"appeared-overwrite.bin", overwriteRaceBytes) ||
        ! ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), overwriteRaceSource, overwriteExpected) || overwriteRaceBytes != overwriteExpected)
    {
        return reject(L"explicit Overwrite after a direct-create collision must use the existing guarded replacement route");
    }

    // One real directory call carries both files through the same bridge. The injected first
    // commit collides after the bytes were written, so the accepted replacement replays that
    // file while the logical task total must count it only once.
    constexpr uint64_t kRetryBytes          = 8'192u;
    constexpr uint64_t kPeerBytes           = 4'096u;
    const std::filesystem::path batchSource = root / L"retry-batch";
    const std::filesystem::path retrySource = batchSource / L"appeared-batch.bin";
    const std::filesystem::path peerSource  = batchSource / L"peer.bin";
    if (! RecreateEmptyDirectory(batchSource) || ! WriteFilledTestFile(retrySource, kRetryBytes, 0x51u) || ! WriteFilledTestFile(peerSource, kPeerBytes, 0x52u))
    {
        return reject(L"multi-file retry source unavailable");
    }
    wil::com_ptr<IFileSystem> batchMtp;
    wil::com_ptr<IFileSystemIO> batchIo;
    wil::com_ptr<IFileSystemDirectoryOperations> batchDirectories;
    hr = createConfiguredMtp(R"json({"directCreateRaceOncePathContains":"appeared-batch.bin"})json", batchMtp, batchIo, batchDirectories);
    if (FAILED(hr) || ! batchDirectories || FAILED(batchDirectories->CreateDirectory(std::wstring(kMtpDestination).c_str())))
        return reject(L"multi-file retry fake MTP setup failed");
    const auto batchDestination = std::filesystem::path(kMtpDestination) / batchSource.filename();
    const auto retryDestination = batchDestination / retrySource.filename();
    const auto peerDestination  = batchDestination / peerSource.filename();
    std::vector<PerfMetricSample> copyMetricsBefore;
    std::vector<PerfMetricSample> accountingBefore;
    if (! TryReadPerfMetricSamples("FileOps.Bridge.Copy", copyMetricsBefore) ||
        ! TryReadPerfMetricSamples("FileOps.SelfTest.BridgeDirectoryAccounting", accountingBefore))
        return reject(L"multi-file retry accounting baseline unavailable");
    bool sawExpectedOccupant         = false;
    uint64_t maximumObservedProgress = 0u;
    const auto batchSummary          = RunCrossProviderTransferAnsweringConflict(state,
                                                                                 operations,
                                                                                 scope.tasks,
                                                                                 state.fsLocal,
                                                                                 batchMtp,
                                                                                 {batchSource},
                                                                                 std::filesystem::path(kMtpDestination),
                                                                                 FolderWindow::FileOperationState::Task::ConflictAction::Overwrite,
                                                                                 FILESYSTEM_COPY,
                                                                                 &maximumObservedProgress,
                                                                                 [&]() noexcept
    {
        std::string occupant;
        const char* properties  = nullptr;
        const std::wstring path = retryDestination.native();
        sawExpectedOccupant     = ReadFileTextFsIo(batchIo, retryDestination, occupant) && occupant == "concurrent occupant preserved" &&
                                  SUCCEEDED(batchIo->GetItemProperties(path.c_str(), &properties)) && properties != nullptr &&
                                  std::string_view(properties).find("\"persistentId\":\"puid-") != std::string_view::npos;
        return sawExpectedOccupant;
    });
    std::vector<PerfMetricSample> copyMetricsAfter;
    std::vector<PerfMetricSample> accountingAfter;
    std::string retryBytes;
    std::string peerBytes;
    std::string expectedRetry;
    std::string expectedPeer;
    const auto completed       = scope.tasks.empty() ? state.completedTasks.end() : state.completedTasks.find(scope.tasks.back());
    uint64_t physicalCopyBytes = 0u;
    const bool haveCopyMetrics = TryReadPerfMetricSamples("FileOps.Bridge.Copy", copyMetricsAfter) && copyMetricsAfter.size() >= copyMetricsBefore.size();
    const bool accountingValid = TryReadPerfMetricSamples("FileOps.SelfTest.BridgeDirectoryAccounting", accountingAfter) &&
                                 accountingAfter.size() == accountingBefore.size() + 1u && accountingAfter.back().value0 == 0u &&
                                 accountingAfter.back().value1 == kRetryBytes + kPeerBytes && accountingAfter.back().hr == S_OK;
    size_t retryCopySamples    = 0u;
    size_t peerCopySamples     = 0u;
    if (haveCopyMetrics)
        for (size_t index = copyMetricsBefore.size(); index < copyMetricsAfter.size(); ++index)
        {
            physicalCopyBytes += copyMetricsAfter[index].value0;
            retryCopySamples += copyMetricsAfter[index].value0 == kRetryBytes ? 1u : 0u;
            peerCopySamples += copyMetricsAfter[index].value0 == kPeerBytes ? 1u : 0u;
        }
    const auto batchChildren = ListCrossProviderChildNames(batchMtp.get(), batchDestination.wstring());
    if (! batchSummary.has_value() || batchSummary->resultHr != S_OK || batchSummary->errorCount != 0u || ! sawExpectedOccupant ||
        completed == state.completedTasks.end() || completed->second.progressCompletedBytes != kRetryBytes + kPeerBytes ||
        maximumObservedProgress > kRetryBytes + kPeerBytes || ! accountingValid || ! haveCopyMetrics || physicalCopyBytes != 2u * kRetryBytes + kPeerBytes ||
        retryCopySamples != 2u || peerCopySamples != 1u || batchChildren.size() != 2u || ! ReadFileTextFsIo(batchIo, retryDestination, retryBytes) ||
        ! ReadFileTextFsIo(batchIo, peerDestination, peerBytes) || ! ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), retrySource, expectedRetry) ||
        ! ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), peerSource, expectedPeer) || retryBytes != expectedRetry || peerBytes != expectedPeer)
    {
        AppendLog(std::format(L"XP-01 multi-file retry: summary={} occupant={} completed={} logical={} maxLogical={} accounting={} accountingBefore={} "
                              L"accountingAfter={} rawTotal={} rawLogical={} physical={} metric={} replaySamples={} "
                              L"peerSamples={} children={}",
                              batchSummary.has_value(),
                              sawExpectedOccupant,
                              completed != state.completedTasks.end(),
                              completed != state.completedTasks.end() ? completed->second.progressCompletedBytes : 0u,
                              maximumObservedProgress,
                              accountingValid,
                              accountingBefore.size(),
                              accountingAfter.size(),
                              accountingAfter.empty() ? 0u : accountingAfter.back().value0,
                              accountingAfter.empty() ? 0u : accountingAfter.back().value1,
                              physicalCopyBytes,
                              haveCopyMetrics,
                              retryCopySamples,
                              peerCopySamples,
                              batchChildren.size()));
        return reject(L"multi-file late-collision retry must preserve logical progress, physical replay and exact destination contents");
    }

    // The fake device replaces the observed PUID during the replacement upload. A fresh
    // generation must ask again; choosing Skip preserves the newer occupant, not the old grant.
    // Recovery must retain the identified temp and its contents beside the newer occupant.
    // The metrics below observe recovery branches; the Compare journal fixtures separately
    // check the retained journal file and are not replaced by this object-safety control.
    const std::filesystem::path changedSource = root / L"guard-race.bin";
    if (! WriteFilledTestFile(changedSource, 4'097u, 0x53u))
        return reject(L"changed-occupant source unavailable");
    wil::com_ptr<IFileSystem> changedMtp;
    wil::com_ptr<IFileSystemIO> changedIo;
    wil::com_ptr<IFileSystemDirectoryOperations> changedDirectories;
    const std::string changedOptions =
        R"json({"directCreateRaceOncePathContains":"guard-race.bin","replaceDestinationDuringOverwriteUpload":"/Fake Phone/Internal Storage/xp01/guard-race.bin"})json";
    hr = createConfiguredMtp(changedOptions, changedMtp, changedIo, changedDirectories);
    if (FAILED(hr) || ! changedDirectories || FAILED(changedDirectories->CreateDirectory(std::wstring(kMtpDestination).c_str())))
        return reject(L"changed-occupant fake MTP setup failed");
    constexpr std::array<std::string_view, 4u> kRecoveryMetrics{"mtp.overwrite.journal_temp_identity_recorded",
                                                                "mtp.overwrite.delete_original_failed",
                                                                "mtp.overwrite.journal_replay_destination_identity_rejected",
                                                                "mtp.overwrite.journal_replay_stale_quarantined"};
    const std::array<HRESULT, 4u> recoveryExpected{S_OK, HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH), HRESULT_FROM_WIN32(ERROR_INVALID_DATA), S_OK};
    std::array<std::vector<PerfMetricSample>, kRecoveryMetrics.size()> recoveryBefore;
    for (size_t index = 0u; index < kRecoveryMetrics.size(); ++index)
        if (! TryReadPerfMetricSamples(kRecoveryMetrics[index], recoveryBefore[index]))
            return reject(L"changed-occupant recovery metrics baseline unavailable");
    const auto changedSummary     = RunCrossProviderTransferAnsweringConflict(state,
                                                                              operations,
                                                                              scope.tasks,
                                                                              state.fsLocal,
                                                                              changedMtp,
                                                                              {changedSource},
                                                                              std::filesystem::path(kMtpDestination),
                                                                              FolderWindow::FileOperationState::Task::ConflictAction::Overwrite,
                                                                              FILESYSTEM_COPY,
                                                                              nullptr,
                                                                              {},
                                                                              FolderWindow::FileOperationState::Task::ConflictAction::Skip);
    const auto changedDestination = std::filesystem::path(kMtpDestination) / changedSource.filename();
    std::string changedBytes;
    const auto changedChildren = ListCrossProviderChildNames(changedMtp.get(), std::filesystem::path(kMtpDestination).wstring());
    const auto temp            = std::ranges::find_if(
        changedChildren, [](const std::wstring& name) noexcept { return name.starts_with(L".guard-race.bin.rs-mtp-overwrite-") && name.ends_with(L".tmp"); });
    const bool exactChildren = changedChildren.size() == 2u && temp != changedChildren.end() &&
                               std::ranges::count_if(changedChildren, [](const std::wstring& name) noexcept { return name == L"guard-race.bin"; }) == 1 &&
                               std::ranges::count_if(changedChildren, [](const std::wstring& name) noexcept {
        return name.starts_with(L".guard-race.bin.rs-mtp-overwrite-") && name.ends_with(L".tmp");
    }) == 1;
    const std::filesystem::path tempDestination = temp != changedChildren.end() ? std::filesystem::path(kMtpDestination) / *temp : std::filesystem::path{};
    std::array<std::string, 2u> persistentIds;
    bool identityRead = exactChildren;
    if (identityRead)
    {
        const std::array<std::filesystem::path, 2u> identityPaths{changedDestination, tempDestination};
        for (size_t index = 0u; index < identityPaths.size(); ++index)
        {
            const char* properties = nullptr;
            if (FAILED(changedIo->GetItemProperties(identityPaths[index].c_str(), &properties)) || properties == nullptr)
            {
                identityRead = false;
                break;
            }
            const auto object = Common::Json::ParseObjectDocument(properties, 0u);
            const auto id     = object ? Common::Json::GetStringMember(object.root, "persistentId", Common::Json::MemberRequirement::Required)
                                       : Common::Json::MemberResult<std::string_view>{};
            if (! id.HasValue() || id.value.empty())
            {
                identityRead = false;
                break;
            }
            persistentIds[index] = id.value;
        }
    }
    const bool changedIdentity = identityRead && persistentIds[0].ends_with("-replaced") && persistentIds[0] != persistentIds[1];
    bool recoveryMetricsValid  = true;
    for (size_t index = 0u; index < kRecoveryMetrics.size(); ++index)
    {
        std::vector<PerfMetricSample> after;
        if (! TryReadPerfMetricSamples(kRecoveryMetrics[index], after) || after.size() != recoveryBefore[index].size() + 1u ||
            after.back().hr != recoveryExpected[index])
        {
            AppendLog(std::format(L"XP-01 changed-occupant recovery metric {} missing or unexpected", index));
            recoveryMetricsValid = false;
        }
    }
    std::string tempBytes;
    std::string expectedTempBytes;
    const bool tempContents = exactChildren && ReadFileTextFsIo(changedIo, tempDestination, tempBytes) &&
                              ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), changedSource, expectedTempBytes) && tempBytes.size() == 4'097u &&
                              tempBytes == expectedTempBytes;
    std::error_code changedSourceError;
    const bool changedSourceExists       = std::filesystem::exists(changedSource, changedSourceError);
    const bool changedDestinationRead    = ReadFileTextFsIo(changedIo, changedDestination, changedBytes);
    const bool changedDestinationMatches = changedDestinationRead && changedBytes == "replaced occupant";
    if (! changedSummary.has_value() || changedSummary->skippedItemCount != 1u || changedSummary->errorCount != 0u || ! changedIdentity || changedSourceError ||
        ! changedSourceExists || ! changedDestinationMatches || ! exactChildren || ! tempContents || ! recoveryMetricsValid)
    {
        AppendLog(std::format(L"XP-01 changed occupant: summary={} skipped={} errors={} changedIdentity={} read={} matches={} bytes={} children={}",
                              changedSummary.has_value(),
                              changedSummary.has_value() ? changedSummary->skippedItemCount : 0u,
                              changedSummary.has_value() ? changedSummary->errorCount : 0u,
                              changedIdentity,
                              changedDestinationRead,
                              changedDestinationMatches,
                              changedBytes.size(),
                              changedChildren.size()));
        return reject(L"changed PUID must be re-prompted and the newer occupant preserved after Skip");
    }

    // A partial upload is not a known conflict. E_FAIL must leave the item Unknown and non-retryable.
    const std::filesystem::path partialMoveSource = root / L"partial-move-source.bin";
    if (! WriteFilledTestFile(partialMoveSource, 4'096u, 0x4Bu))
    {
        return reject(L"partial direct-create source unavailable");
    }
    wil::com_ptr<IFileSystem> partialMtp;
    wil::com_ptr<IFileSystemIO> partialIo;
    wil::com_ptr<IFileSystemDirectoryOperations> partialDirectories;
    const std::string partialOptions = R"json({"directCreateFailOncePathContains":"partial-move-source.bin","directCreateFailAfterBytes":17})json";
    hr                               = createConfiguredMtp(partialOptions, partialMtp, partialIo, partialDirectories);
    if (FAILED(hr) || ! partialDirectories || FAILED(partialDirectories->CreateDirectory(std::wstring(kMtpDestination).c_str())))
    {
        return reject(L"partial direct-create fake MTP setup failed");
    }
    const auto partialSummary                      = RunCrossProviderTransferFrom(state,
                                                                                  operations,
                                                                                  scope.tasks,
                                                                                  state.fsLocal,
                                                                                  partialMtp,
                                                                                  {partialMoveSource},
                                                                                  std::filesystem::path(kMtpDestination),
                                                                                  false,
                                                                                  FILESYSTEM_FLAG_RECURSIVE,
                                                                                  FILESYSTEM_MOVE);
    const std::filesystem::path partialDestination = std::filesystem::path(kMtpDestination) / partialMoveSource.filename();
    std::string partialBytes;
    std::string partialMoveSourceBytes;
    const auto partialWriteCalls  = readWriteCallCount(partialIo.get(), partialDestination.native());
    const auto partialCompletion  = scope.tasks.empty() ? state.completedTasks.end() : state.completedTasks.find(scope.tasks.back());
    const bool partialCommitError = partialSummary.has_value() && std::ranges::any_of(partialSummary->issueDiagnostics, [](const auto& issue) noexcept {
        return issue.category == L"bridge.commit" && issue.severity == FolderWindow::FileOperationState::DiagnosticSeverity::Error && issue.status == E_FAIL;
    });
    std::error_code partialSourceError;
    const bool partialSourceExists       = std::filesystem::exists(partialMoveSource, partialSourceError);
    const bool partialDestinationRead    = ReadFileTextFsIo(partialIo, partialDestination, partialBytes);
    const bool partialSourceRead         = ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), partialMoveSource, partialMoveSourceBytes);
    const bool partialDestinationMatches = partialBytes == std::string(17u, '\x4B');
    const bool partialSourceMatches      = partialMoveSourceBytes == std::string(4'096u, '\x4B');
    if (! partialSummary.has_value() || partialSummary->resultHr != HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE) || partialSummary->indeterminateItemCount != 1u ||
        partialSummary->unknownPublicationItemCount != 1u || partialSummary->errorCount == 0u || partialSummary->retainedSourceCount != 1u ||
        ! partialCommitError || partialCompletion == state.completedTasks.end() || partialCompletion->second.conflictPromptCount != 0u || partialSourceError ||
        ! partialSourceExists || ! partialWriteCalls.has_value() || partialWriteCalls.value() != 1u || ! partialDestinationRead ||
        ! partialDestinationMatches || ! partialSourceRead || ! partialSourceMatches)
    {
        AppendLog(std::format(L"XP-01 partial Move: summary={} hr=0x{:08X} unknown={} indeterminate={} retained={} errors={} commitError={} "
                              L"completion={} prompts={} sourceExists={} sourceError={} writesPresent={} writes={} destinationRead={} destinationSize={} "
                              L"destinationMatches={} sourceRead={} sourceSize={} sourceMatches={}",
                              partialSummary.has_value(),
                              partialSummary ? static_cast<unsigned long>(partialSummary->resultHr) : 0ul,
                              partialSummary ? partialSummary->unknownPublicationItemCount : 0u,
                              partialSummary ? partialSummary->indeterminateItemCount : 0u,
                              partialSummary ? partialSummary->retainedSourceCount : 0u,
                              partialSummary ? partialSummary->errorCount : 0u,
                              partialCommitError,
                              partialCompletion != state.completedTasks.end(),
                              partialCompletion != state.completedTasks.end() ? partialCompletion->second.conflictPromptCount : 0u,
                              partialSourceExists,
                              partialSourceError.value(),
                              partialWriteCalls.has_value(),
                              partialWriteCalls.value_or(0u),
                              partialDestinationRead,
                              partialBytes.size(),
                              partialDestinationMatches,
                              partialSourceRead,
                              partialMoveSourceBytes.size(),
                              partialSourceMatches));
        return reject(L"partial direct Commit must retain the source, preserve partial destination bytes, and report Unknown without retry");
    }

    // Copy has no source-removal phase, but the same ambiguous direct commit must not offer
    // Retry or start another upload: retain the partial object and report the original error.
    const std::filesystem::path partialCopySource = root / L"partial-copy-source.bin";
    if (! WriteFilledTestFile(partialCopySource, 4'098u, 0x5Cu))
        return reject(L"partial direct-create Copy source unavailable");
    wil::com_ptr<IFileSystem> partialCopyMtp;
    wil::com_ptr<IFileSystemIO> partialCopyIo;
    wil::com_ptr<IFileSystemDirectoryOperations> partialCopyDirectories;
    const std::string partialCopyOptions = R"json({"directCreateFailOncePathContains":"partial-copy-source.bin","directCreateFailAfterBytes":17})json";
    hr                                   = createConfiguredMtp(partialCopyOptions, partialCopyMtp, partialCopyIo, partialCopyDirectories);
    if (FAILED(hr) || ! partialCopyDirectories || FAILED(partialCopyDirectories->CreateDirectory(std::wstring(kMtpDestination).c_str())))
        return reject(L"partial direct-create Copy fake MTP setup failed");
    const auto partialCopySummary     = RunCrossProviderTransferFrom(state,
                                                                     operations,
                                                                     scope.tasks,
                                                                     state.fsLocal,
                                                                     partialCopyMtp,
                                                                     {partialCopySource},
                                                                     std::filesystem::path(kMtpDestination),
                                                                     false,
                                                                     FILESYSTEM_FLAG_RECURSIVE,
                                                                     FILESYSTEM_COPY);
    const auto partialCopyDestination = std::filesystem::path(kMtpDestination) / partialCopySource.filename();
    const auto partialCopyWriteCalls  = readWriteCallCount(partialCopyIo.get(), partialCopyDestination.native());
    const auto partialCopyCompletion  = scope.tasks.empty() ? state.completedTasks.end() : state.completedTasks.find(scope.tasks.back());
    const bool partialCopyCommitError = partialCopySummary.has_value() && std::ranges::any_of(partialCopySummary->issueDiagnostics,
                                                                                              [](const auto& issue) noexcept
    { return issue.category == L"bridge.commit" && issue.severity == FolderWindow::FileOperationState::DiagnosticSeverity::Error && issue.status == E_FAIL; });
    std::error_code partialCopySourceError;
    const bool partialCopySourceExists = std::filesystem::exists(partialCopySource, partialCopySourceError);
    std::string partialCopyBytes;
    std::string partialCopySourceBytes;
    const bool partialCopyDestinationRead    = ReadFileTextFsIo(partialCopyIo, partialCopyDestination, partialCopyBytes);
    const bool partialCopySourceRead         = ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), partialCopySource, partialCopySourceBytes);
    const bool partialCopyDestinationMatches = partialCopyBytes == std::string(17u, '\x5C');
    const bool partialCopySourceMatches      = partialCopySourceBytes == std::string(4'098u, '\x5C');
    if (! partialCopySummary.has_value() || partialCopySummary->resultHr != HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE) ||
        partialCopySummary->indeterminateItemCount != 1u || partialCopySummary->unknownPublicationItemCount != 1u || partialCopySummary->errorCount == 0u ||
        partialCopySummary->retainedSourceCount != 1u || ! partialCopyCommitError || partialCopyCompletion == state.completedTasks.end() ||
        partialCopyCompletion->second.conflictPromptCount != 0u || partialCopySourceError || ! partialCopySourceExists || ! partialCopyWriteCalls.has_value() ||
        partialCopyWriteCalls.value() != 1u || ! partialCopyDestinationRead || ! partialCopyDestinationMatches || ! partialCopySourceRead ||
        ! partialCopySourceMatches)
    {
        AppendLog(std::format(L"XP-01 partial Copy: summary={} hr=0x{:08X} unknown={} indeterminate={} retained={} errors={} commitError={} "
                              L"completion={} prompts={} sourceExists={} sourceError={} writesPresent={} writes={} destinationRead={} destinationSize={} "
                              L"destinationMatches={} sourceRead={} sourceSize={} sourceMatches={}",
                              partialCopySummary.has_value(),
                              partialCopySummary ? static_cast<unsigned long>(partialCopySummary->resultHr) : 0ul,
                              partialCopySummary ? partialCopySummary->unknownPublicationItemCount : 0u,
                              partialCopySummary ? partialCopySummary->indeterminateItemCount : 0u,
                              partialCopySummary ? partialCopySummary->retainedSourceCount : 0u,
                              partialCopySummary ? partialCopySummary->errorCount : 0u,
                              partialCopyCommitError,
                              partialCopyCompletion != state.completedTasks.end(),
                              partialCopyCompletion != state.completedTasks.end() ? partialCopyCompletion->second.conflictPromptCount : 0u,
                              partialCopySourceExists,
                              partialCopySourceError.value(),
                              partialCopyWriteCalls.has_value(),
                              partialCopyWriteCalls.value_or(0u),
                              partialCopyDestinationRead,
                              partialCopyBytes.size(),
                              partialCopyDestinationMatches,
                              partialCopySourceRead,
                              partialCopySourceBytes.size(),
                              partialCopySourceMatches));
        return reject(L"partial direct Copy Commit must retain the source and partial bytes, report Unknown, and never offer or perform Retry");
    }
    Debug::Perf::Emit(L"FileOps.SelfTest.CrossProviderMtpNewFile", L"local-to-mtp=new-file+new-folder;no-temp-left", 0u, 2u, 0u, S_OK);
    return true;
}

[[nodiscard]] bool RunFileOpsCrossProviderMtpNewFileChecks(SelfTestState& state) noexcept
{
    auto* const operations = TryGetFileOps(TryGetFolderWindow(state.mainWindow));
    if (! operations || ! CancelOutstandingSelfTestOperations(operations))
    {
        AppendLog(L"XP-01 requires an initial worker quiet point before redirecting MTP journal state.");
        return false;
    }

    try
    {
        std::wstring id;
        if (FAILED(Common::Settings::CreateConnectionProfileId(id)) || id.empty())
        {
            AppendLog(L"XP-01 could not create an isolated journal sandbox identifier.");
            return false;
        }
        const SelfTest::TestSandbox sandbox = SelfTest::AcquireTestSandbox(SelfTest::SelfTestSuite::FileOperations, std::format(L"xp01-mtp-journal-{}", id));
        std::error_code emptyError;
        if (! sandbox.IsValid() || ! std::filesystem::is_empty(sandbox.root, emptyError) || emptyError)
        {
            AppendLog(L"XP-01 isolated journal sandbox is unavailable or not empty.");
            return false;
        }
        using RedSalamander::TestSupport::ReadEnvironmentValue;
        using RedSalamander::TestSupport::ScopedEnvironmentVariable;
        const auto original = ReadEnvironmentValue(L"LOCALAPPDATA");
        if (original.error != ERROR_SUCCESS)
        {
            AppendLog(L"XP-01 could not capture the original journal environment.");
            return false;
        }
        bool strictDrainSucceeded = true;
        bool casePassed           = false;
        {
            const std::wstring sandboxPath = sandbox.root.wstring();
            const ScopedEnvironmentVariable journalEnvironment(L"LOCALAPPDATA", sandboxPath);
            // The inner call owns every fake instance and its module. Its strict scope joins
            // owned workers before those objects and this environment lease are released.
            casePassed = RunFileOpsCrossProviderMtpNewFileChecksIsolated(state, strictDrainSucceeded);
        }
        const auto restored = ReadEnvironmentValue(L"LOCALAPPDATA");
        if (restored.error != ERROR_SUCCESS || restored.value != original.value)
        {
            AppendLog(L"XP-01 could not verify restoration of the journal environment.");
            return false;
        }
        return casePassed && strictDrainSucceeded;
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::system_error& error)
    {
        // Environment ownership is a fixture boundary; report the failure after RAII restoration.
        Debug::Error(L"XP-01 isolated journal environment failed: {}", error.code().value());
        return false;
    }
}

// These Mark of the Web fixtures must use a sandbox volume that supports named streams.
[[nodiscard]] std::optional<bool> OwnedFixtureSupportsNamedStreams(const std::filesystem::path& path) noexcept
{
    const wil::unique_hfile handle(
        CreateFileW(path.c_str(), FILE_READ_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, 0, nullptr));
    DWORD fileSystemFlags = 0;
    if (! handle || ! GetVolumeInformationByHandleW(handle.get(), nullptr, 0, nullptr, nullptr, &fileSystemFlags, nullptr, 0))
        return std::nullopt;
    return (fileSystemFlags & FILE_NAMED_STREAMS) != 0u;
}

[[nodiscard]] bool RunFileOpsVirtualPaneMoveFolderPickerChecks(SelfTestState& state) noexcept
{
    using namespace std::chrono_literals;
    constexpr auto sourcePane          = FolderWindow::Pane::Left;
    constexpr std::wstring_view leaf   = L"workshop inventory.txt";
    constexpr std::string_view payload = "Inventory from the virtual source pane.";
    const auto reject                  = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Virtual pane Move folder picker: {}", reason));
        return false;
    };

    Common::Settings::Settings settings{};
    wil::unique_hwnd privateHost(
        CreateWindowExW(WS_EX_NOACTIVATE, L"STATIC", L"", WS_POPUP, 0, 0, 640, 480, nullptr, nullptr, GetModuleHandleW(nullptr), nullptr));
    FolderWindow owner;
    owner.SetSettings(&settings);
    if (! privateHost || ! owner.Create(privateHost.get(), 0, 0, 640, 480) || FAILED(owner.SetFileSystemPluginForPane(sourcePane, kPluginIdDummy)))
        return reject(L"the private virtual pane could not be created");

    auto* operations            = owner.DebugGetFileOperationState();
    const HWND sourceView       = owner.GetFolderViewHwnd(sourcePane);
    const auto* dummyEntry      = FindLoadedPluginEntry(kPluginIdDummy);
    const auto sourceFileSystem = owner.GetFileSystem(sourcePane);
    const auto sourceIo         = sourceFileSystem ? sourceFileSystem.try_query<IFileSystemIO>() : wil::com_ptr<IFileSystemIO>{};
    const auto localIo          = state.fsLocal ? state.fsLocal.try_query<IFileSystemIO>() : wil::com_ptr<IFileSystemIO>{};
    if (! operations || ! sourceView || ! dummyEntry || dummyEntry->shortId.empty() || ! sourceIo || ! localIo)
        return reject(L"the virtual source and Local destination routes were unavailable");

    const auto fixtureName                 = std::format(L"i66-move-picker-{}-{}", GetCurrentProcessId(), GetTickCount64());
    const std::filesystem::path sourceRoot = L"/" + fixtureName;
    const auto source                      = sourceRoot / leaf;
    const auto destination                 = state.tempRoot / fixtureName;
    const auto copied                      = destination / leaf;
    std::error_code error;
    if (! std::filesystem::create_directory(destination, error) || ! EnsureDummyFolderExists(sourceFileSystem.get(), sourceRoot.native()))
        return reject(L"the owned source and destination directories could not be created");

    const bool autoAccept                   = HostGetAutoAcceptPrompts();
    const HostPromptResult originalOverride = HostGetTestPromptResultOverride();
    const auto restorePrompt                = wil::scope_exit([&]() noexcept
    {
        FolderView::DebugSetNextMoveSelectedItemsDestinationForSelfTest(std::nullopt);
        HostSetAutoAcceptPrompts(autoAccept);
        HostSetTestPromptResultOverride(originalOverride);
    });
    const auto removeVirtualFixture         = [&]() noexcept
    {
        return CancelOutstandingSelfTestOperations(operations) &&
               SUCCEEDED(sourceFileSystem->DeleteItem(sourceRoot.c_str(), FILESYSTEM_FLAG_RECURSIVE, nullptr, nullptr, nullptr));
    };
    auto removeOnFailure = wil::scope_exit([&]() noexcept { static_cast<void>(removeVirtualFixture()); });
    if (! WriteFileTextFsIo(sourceIo, source, payload))
        return reject(L"the virtual source file could not be written");

    const auto displayedRoot = MakePluginDisplayPath(dummyEntry->shortId, sourceRoot.native());
    owner.SetFolderPath(sourcePane, displayedRoot);
    const auto listed = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return CurrentPanePathEquals(&owner, sourcePane, displayedRoot) && owner.DebugHasItemDisplayName(sourcePane, leaf);
    }, {.timeout = SelfTest::Scale(10s), .operationName = L"virtual Move folder picker listing"});
    if (! listed.conditionMet)
        return reject(listed.timeoutDiagnostic);
    owner.SetPaneSelectionByDisplayNamePredicate(sourcePane, [](std::wstring_view name) noexcept { return name == leaf; });
    if (owner.DebugGetSelectedCount(sourcePane) != 1u || ! owner.DebugIsItemSelected(sourcePane, leaf))
        return reject(L"the unique virtual source file was not selected");

    size_t completionCount = 0u;
    std::optional<FolderWindow::FileOperationCompletedEvent> completed;
    const auto completionWatch = owner.AddFileOperationCompletedCallback([&](const FolderWindow::FileOperationCompletedEvent& event)
    {
        ++completionCount;
        completed = event;
    });
    const auto detach          = wil::scope_exit([&]() noexcept { owner.RemoveFileOperationCompletedCallback(completionWatch); });
    HostSetAutoAcceptPrompts(false);
    const auto invokePicker = [&](HostPromptResult response) noexcept
    {
        HostSetTestPromptResultOverride(response);
        const uint64_t promptsBefore = HostGetTestPromptRequestCount();
        FolderView::DebugSetNextMoveSelectedItemsDestinationForSelfTest(destination);
        SendMessageW(sourceView, WM_COMMAND, MAKEWPARAM(IDM_FOLDERVIEW_CONTEXT_MOVE, 0), 0);
        HostPromptDebugSnapshot prompt{};
        return HostGetTestPromptRequestCount() == promptsBefore + 1u && HostGetTestLastPromptDebugSnapshot(prompt) &&
               prompt.presentation == HOST_PROMPT_PRESENTATION_COPY && prompt.defaultResult == HOST_PROMPT_RESULT_CANCEL && ! prompt.hasFileOperationOptions &&
               prompt.message.find(destination.native()) != std::wstring::npos;
    };

    std::string sourceBytes;
    if (! invokePicker(HOST_PROMPT_RESULT_CANCEL) || operations->HasActiveOperations() || completionCount != 0u || std::filesystem::exists(copied, error) ||
        error || ! ReadFileTextFsIo(sourceIo, source, sourceBytes) || sourceBytes != payload)
        return reject(L"Cancel did not leave both endpoints untouched after one Copy-only question");
    const uint64_t promptsBefore = HostGetTestPromptRequestCount();
    if (! invokePicker(HOST_PROMPT_RESULT_OK))
        return reject(L"Copy did not ask once for the captured Local destination");
    const auto finished = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return completed.has_value() && ! operations->HasActiveOperations();
    }, {.timeout = SelfTest::Scale(10s), .operationName = L"virtual Move folder picker completion"});
    if (! finished.conditionMet)
        return reject(finished.timeoutDiagnostic);

    std::string copiedBytes;
    if (completionCount != 1u || completed->operation != FILESYSTEM_MOVE || completed->sourcePane != sourcePane ||
        completed->destinationFolder != destination || completed->sourcePaths.size() != 1u || completed->sourcePaths.front().filename() != leaf ||
        completed->hr != S_FALSE || completed->itemOutcomes.size() != 1u ||
        completed->itemOutcomes.front().publication != FileOperations::PublicationState::Published ||
        completed->itemOutcomes.front().sourceDisposition != FileOperations::SourceDisposition::Retained ||
        HostGetTestPromptRequestCount() != promptsBefore + 1u || ! ReadFileTextFsIo(localIo, copied, copiedBytes) || copiedBytes != payload ||
        ! ReadFileTextFsIo(sourceIo, source, sourceBytes) || sourceBytes != payload)
        return reject(L"the captured route did not publish one matching Local copy while keeping the virtual source");

    static_cast<void>(removeOnFailure.release());
    if (! removeVirtualFixture())
        return reject(L"the owned virtual source fixture could not be retired");
    AppendLog(L"Virtual pane Move folder picker kept the source on Cancel, then published the matching Local copy with one question and one receipt.");
    return true;
}

[[nodiscard]] bool RunFileOpsLateMoveMetadataLossChecks(SelfTestState& state)
{
    const auto reject = [](std::wstring_view reason)
    {
        AppendLog(std::format(L"Late Move metadata loss: {}", reason));
        return false;
    };
    auto* operations = state.fileOps;
    if (! operations || ! state.fsLocal || ! state.fsDummy || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"the owned File Operations engine or providers are unavailable");

    const auto root                               = state.tempRoot / L"late-move-metadata-loss";
    const auto source                             = root / L"downloaded.bin";
    const auto zone                               = std::filesystem::path(source.native() + L":Zone.Identifier");
    constexpr std::wstring_view destinationFolder = L"/late-move-metadata-loss";
    constexpr std::string_view payload            = "Local Move through a writer that proves only the published content.";
    constexpr std::string_view markOfTheWeb       = "[ZoneTransfer]\r\nZoneId=3\r\n";
    const auto sourceIo                           = state.fsLocal.query<IFileSystemIO>();
    const auto destinationIo                      = state.fsDummy.query<IFileSystemIO>();
    if (! RecreateEmptyDirectory(root) || ! WriteFileTextFsIo(sourceIo, source, payload))
        return reject(L"could not create the Local source");
    const auto removeLocal = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });

    const auto supportsNamedStreams = OwnedFixtureSupportsNamedStreams(source);
    if (! supportsNamedStreams.has_value())
        return reject(L"could not read the owned source volume capabilities");
    if (! supportsNamedStreams.value())
    {
        AppendLog(L"Late Move metadata loss skipped because the owned sandbox volume does not support named streams.");
        return true;
    }

    if (! WriteFileTextFsIo(sourceIo, zone, markOfTheWeb) || ! EnsureDummyFolderExists(state.fsDummy.get(), destinationFolder))
        return reject(L"could not write Mark of the Web or create the Dummy destination");
    const std::filesystem::path destination(destinationFolder);
    const auto removeDestination = wil::scope_exit([&]() noexcept
    { static_cast<void>(state.fsDummy->DeleteItem(destination.c_str(), FILESYSTEM_FLAG_RECURSIVE, nullptr, nullptr, nullptr)); });
    CrossProviderCaseScope scope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = true;
    const auto summary                                        = RunCrossProviderTransferFrom(
        state, operations, scope.tasks, state.fsLocal, state.fsDummy, {source}, destination, false, FILESYSTEM_FLAG_RECURSIVE, FILESYSTEM_MOVE);
    if (! summary)
        return reject(L"the Move did not finish without an additional consent");
    if (summary->resultHr != S_FALSE || summary->publishedItemCount != 1u || summary->verifiedItemCount != 1u || summary->errorCount != 0u)
        return reject(std::format(L"expected one verified copy with its source kept. hr=0x{:08X} diagnostics=[{}]",
                                  static_cast<unsigned long>(summary->resultHr),
                                  DescribeCrossProviderDiagnostics(summary.value())));

    const auto& results = state.completedTasks.at(scope.tasks.back()).sourceItemResults;
    if (results.size() != 1u || ! results.front() || results.front()->publication != FileOperations::PublicationState::Published ||
        results.front()->sourceDisposition != FileOperations::SourceDisposition::Retained)
        return reject(L"the typed result did not preserve both publication and retention");
    std::string original;
    std::string originalZone;
    std::string published;
    if (! ReadFileTextFsIo(sourceIo, source, original) || original != payload || ! ReadFileTextFsIo(sourceIo, zone, originalZone) ||
        originalZone != markOfTheWeb || ! ReadFileTextFsIo(destinationIo, destination / source.filename(), published) || published != payload)
        return reject(L"source content, source Mark of the Web, or published content changed unexpectedly");
    if (! std::ranges::any_of(summary->issueDiagnostics, [](const auto& diagnostic) noexcept {
        return diagnostic.category == L"metadata.motw.lost" && diagnostic.severity == FolderWindow::FileOperationState::DiagnosticSeverity::Warning;
    }))
        return reject(L"the known loss is missing from Issues");

    AppendLog(L"The published Move copy stayed verified, and the source and its Mark of the Web were retained without another question.");
    return true;
}

[[nodiscard]] bool RunFileOpsCopyMetadataConsentChecks(SelfTestState& state)
{
    using State       = FolderWindow::FileOperationState;
    using Task        = State::Task;
    using Action      = Task::ConflictAction;
    using Bucket      = Task::ConflictBucket;
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Copy security metadata consent: {}", reason));
        return false;
    };

    auto* operations = state.fileOps;
    if (! operations || ! state.fsLocal || ! state.fsDummy || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"the Local and Dummy test providers or task engine are unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"the no-activation guard is unavailable");

    constexpr size_t markedFileCount = 50u;
    constexpr std::string_view body  = "Copy body with a Mark of the Web.";
    constexpr std::string_view mark  = "[ZoneTransfer]\r\nZoneId=3\r\n";
    constexpr std::string_view notes = "A separate named stream.";
    const auto root                  = state.tempRoot / L"copy-security-metadata-consent";
    const auto sourceFolder          = root / L"source";
    const auto markedFile            = sourceFolder / L"marked-00.bin";
    const auto localIo               = state.fsLocal.query<IFileSystemIO>();
    const auto dummyIo               = state.fsDummy.query<IFileSystemIO>();
    if (! RecreateEmptyDirectory(sourceFolder) || ! WriteFileTextFsIo(localIo, markedFile, body))
        return reject(L"the owned Local source fixture could not be created");
    const auto removeRoot = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const auto streams    = OwnedFixtureSupportsNamedStreams(markedFile);
    if (! streams)
        return reject(L"named-stream support could not be determined for the owned volume");
    if (! *streams)
    {
        AppendLog(L"Copy security metadata consent skipped on an owned volume without named streams.");
        return true;
    }

    std::vector<std::filesystem::path> sources;
    sources.reserve(markedFileCount + 1u);
    for (size_t index = 0u; index < markedFileCount; ++index)
    {
        const auto source = sourceFolder / std::format(L"marked-{:02}.bin", index);
        const auto zone   = std::filesystem::path(source.native() + L":Zone.Identifier");
        if ((index != 0u && ! WriteFileTextFsIo(localIo, source, body)) || ! WriteFileTextFsIo(localIo, zone, mark))
            return reject(L"could not seed a marked file");
        sources.push_back(source);
    }
    const auto extraSource = sourceFolder / L"marked-and-named-stream.bin";
    const auto extraZone   = std::filesystem::path(extraSource.native() + L":Zone.Identifier");
    const auto extraStream = std::filesystem::path(extraSource.native() + L":notes");
    if (! WriteFileTextFsIo(localIo, extraSource, body) || ! WriteFileTextFsIo(localIo, extraZone, mark) || ! WriteFileTextFsIo(localIo, extraStream, notes))
        return reject(L"could not seed the file with a second security metadata class");
    sources.push_back(extraSource);

    const auto hasBytes = [](const wil::com_ptr<IFileSystemIO>& io, const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string actual;
        return ReadFileTextFsIo(io, path, actual) && actual == expected;
    };
    const auto isAbsent = [](const wil::com_ptr<IFileSystemIO>& io, const std::filesystem::path& path) noexcept
    {
        unsigned long attributes = 0u;
        const HRESULT hr         = io->GetAttributes(path.c_str(), &attributes);
        return hr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || hr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
    };
    const auto isCopyConsent = [](const Task::ConflictPromptState& prompt) noexcept
    {
        return prompt.bucket == Bucket::MetadataLoss && prompt.deferredConsent && prompt.defaultAction == Action::Cancel && prompt.actionCount == 3u &&
               PromptHasAction(prompt, Action::Proceed) && PromptHasAction(prompt, Action::Skip) && PromptHasAction(prompt, Action::Cancel);
    };
    struct Answer
    {
        Action action   = Action::Cancel;
        bool applyToAll = false;
    };
    const auto runCopy = [&](CrossProviderCaseScope& scope,
                             const wil::com_ptr<IFileSystem>& destination,
                             const std::filesystem::path& destinationFolder,
                             std::vector<std::filesystem::path> inputs,
                             auto&& decide) -> std::optional<State::CompletedTaskSummary>
    {
        const auto admitted = StartFileOperationAndGetId(operations,
                                                         FILESYSTEM_COPY,
                                                         FolderWindow::Pane::Left,
                                                         FolderWindow::Pane::Right,
                                                         state.fsLocal,
                                                         std::move(inputs),
                                                         destinationFolder,
                                                         FILESYSTEM_FLAG_RECURSIVE,
                                                         false,
                                                         0u,
                                                         State::ExecutionMode::PerItem,
                                                         false,
                                                         destination);
        if (! admitted)
            return std::nullopt;
        const uint64_t taskId = *admitted;
        scope.tasks.push_back(taskId);
        size_t answeredCount        = 0u;
        uint64_t answeredGeneration = 0u;
        bool unexpectedPrompt       = false;
        const auto settled          = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* task        = operations->FindTask(taskId);
            const auto prompt = TryGetConflictPromptCopy(task);
            if (task && prompt && prompt->buttonsPublishable && ! prompt->metadataLoading && prompt->generation != answeredGeneration)
            {
                const auto answer = decide(*task, *prompt, answeredCount);
                if (! answer || ! task->SubmitConflictDecision(prompt->generation, answer->action, answer->applyToAll))
                {
                    AppendLog(std::format(L"Copy security metadata consent: unexpected question {} for '{}' after {} answers.",
                                          static_cast<unsigned int>(prompt->bucket),
                                          prompt->sourcePath,
                                          answeredCount));
                    unexpectedPrompt = true;
                    return true;
                }
                answeredGeneration = prompt->generation;
                ++answeredCount;
            }
            return task == nullptr && state.completedTasks.contains(taskId);
        },
            {.timeout = SelfTest::Scale(kCrossProviderWait), .operationName = L"Copy security metadata consent"});
        return settled.conditionMet && ! unexpectedPrompt && answeredCount == 2u ? FindCrossProviderSummary(operations, taskId) : std::nullopt;
    };

    {
        const std::filesystem::path virtualFolder = L"/copy-security-metadata-consent";
        if (! EnsureDummyFolderExists(state.fsDummy.get(), virtualFolder.native()))
            return reject(L"the Dummy destination could not be created");
        const auto removeDestination = wil::scope_exit([&]() noexcept
        { static_cast<void>(state.fsDummy->DeleteItem(virtualFolder.c_str(), FILESYSTEM_FLAG_RECURSIVE, nullptr, nullptr, nullptr)); });
        CrossProviderCaseScope scope(state, operations);
        // Verify dispatches the selected files in order, and Dummy verifies through its final writer.
        EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = true;
        const auto summary = runCopy(scope,
                                     state.fsDummy,
                                     virtualFolder,
                                     sources,
                                     [&](Task& task, const Task::ConflictPromptState& prompt, size_t count) noexcept -> std::optional<Answer>
        {
            const auto leaf = std::filesystem::path(prompt.sourcePath).filename();
            if (! isCopyConsent(prompt) || ! isAbsent(dummyIo, virtualFolder / leaf) || task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) != 0u)
                return std::nullopt;
            if (count == 0u && leaf == markedFile.filename() && prompt.applyToAllEligible &&
                ListCrossProviderChildNames(state.fsDummy.get(), virtualFolder.native()).empty())
                return Answer{.action = Action::Proceed, .applyToAll = true};
            if (count == 1u && leaf == extraSource.filename() &&
                ListCrossProviderChildNames(state.fsDummy.get(), virtualFolder.native()).size() == markedFileCount)
                return Answer{.action = Action::Skip};
            return std::nullopt;
        });
        if (! summary)
            return reject(L"the final writer must ask once for the 50 matching files and again for the wider loss mask");
        if (summary->resultHr != S_FALSE || summary->completedWorkItemCount != markedFileCount || summary->publishedItemCount != markedFileCount ||
            summary->verifiedItemCount != markedFileCount || summary->skippedWorkItemCount != 1u || summary->copiedSourceRetainedWorkItemCount != 0u ||
            summary->errorCount != 0u || summary->warningCount != 0u)
            return reject(std::format(L"the final writer reported unexpected results or warnings [{}]", DescribeCrossProviderDiagnostics(*summary)));
        for (const auto& source : sources)
        {
            const auto destination = virtualFolder / source.filename();
            const auto zone        = std::filesystem::path(source.native() + L":Zone.Identifier");
            if (! hasBytes(localIo, source, body) || ! hasBytes(localIo, zone, mark) ||
                (source == extraSource ? ! isAbsent(dummyIo, destination) : ! hasBytes(dummyIo, destination, body)))
                return reject(L"the final writer changed source content or published an unexpected destination");
        }
        if (! hasBytes(localIo, extraStream, notes) || ListCrossProviderChildNames(state.fsDummy.get(), virtualFolder.native()).size() != markedFileCount)
            return reject(L"the final writer changed the extra stream or left an unexpected entry");

        const auto changingSource      = sourceFolder / L"changed-during-consent.bin";
        const auto changingZone        = std::filesystem::path(changingSource.native() + L":Zone.Identifier");
        const auto addedStream         = std::filesystem::path(changingSource.native() + L":added-during-consent");
        const auto changingDestination = virtualFolder / changingSource.filename();
        if (! WriteFileTextFsIo(localIo, changingSource, body) || ! WriteFileTextFsIo(localIo, changingZone, mark))
            return reject(L"the initially Mark-only race fixture could not be seeded");
        const auto changedSummary = runCopy(scope,
                                            state.fsDummy,
                                            virtualFolder,
                                            {changingSource},
                                            [&](Task& task, const Task::ConflictPromptState& prompt, size_t count) noexcept -> std::optional<Answer>
        {
            if (! isCopyConsent(prompt) || std::filesystem::path(prompt.sourcePath).filename() != changingSource.filename() ||
                ! isAbsent(dummyIo, changingDestination) || task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) != 0u)
                return std::nullopt;
            if (count == 0u && prompt.decisionScope.metadataLossMask == FILESYSTEM_METADATA_MOTW && WriteFileTextFsIo(localIo, addedStream, notes))
                return Answer{.action = Action::Proceed};
            if (count == 1u && prompt.decisionScope.metadataLossMask == (FILESYSTEM_METADATA_MOTW | FILESYSTEM_METADATA_ALTERNATE_STREAMS))
                return Answer{.action = Action::Skip};
            return std::nullopt;
        });
        if (! changedSummary)
            return reject(L"the final writer did not ask a second time after another stream was added during consent");
        const auto& changedResults = state.completedTasks.at(scope.tasks.back()).sourceItemResults;
        if (changedSummary->resultHr != S_FALSE || changedSummary->publishedItemCount != 0u || changedSummary->completedWorkItemCount != 0u ||
            changedSummary->skippedWorkItemCount != 1u || ! changedSummary->quietUserChoice || changedSummary->warningCount != 0u ||
            changedSummary->errorCount != 0u || changedResults.size() != 1u || ! changedResults.front() ||
            changedResults.front()->completion != FileOperations::ItemCompletion::Skipped ||
            changedResults.front()->publication != FileOperations::PublicationState::NotPublished || ! isAbsent(dummyIo, changingDestination) ||
            ! hasBytes(localIo, changingSource, body) || ! hasBytes(localIo, changingZone, mark) || ! hasBytes(localIo, addedStream, notes))
            return reject(L"refusing the widened loss did not keep all source streams and leave the destination untouched");
    }

    const auto shareStatus = ProbeLoopbackShare(state.tempRoot);
    if (shareStatus == LoopbackShareStatus::Refused)
        return reject(L"the owned loopback share alias was refused");
    if (shareStatus == LoopbackShareStatus::Unreachable)
    {
        AppendLog(L"Copy security metadata consent passed the final writer batch. The owned staging share is unreachable.");
        return true;
    }

    constexpr std::string_view oldBody = "The destination data retained after declining metadata loss.";
    const auto destinationFolder       = root / L"destination";
    const auto oldDestination          = destinationFolder / extraSource.filename();
    if (! RecreateEmptyDirectory(destinationFolder) || ! WriteFileTextFsIo(localIo, oldDestination, oldBody))
        return reject(L"the occupied stage destination could not be seeded");
    constexpr uint32_t mask = FILESYSTEM_METADATA_MOTW | FILESYSTEM_METADATA_ALTERNATE_STREAMS;
    const auto maskText     = std::to_wstring(mask);
    const RedSalamander::TestSupport::ScopedEnvironmentVariable failMetadata(L"REDSALAMANDER_FILEOPS_METADATA_FAIL_MASK", maskText);
    CrossProviderCaseScope stagedScope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;

    for (const Action refusal : {Action::Skip, Action::Cancel})
    {
        const auto summary = runCopy(stagedScope,
                                     state.fsLocal,
                                     LoopbackShareAlias(destinationFolder),
                                     {extraSource},
                                     [&](Task& task, const Task::ConflictPromptState& prompt, size_t count) noexcept -> std::optional<Answer>
        {
            if (count == 0u && prompt.bucket == Bucket::RegularFileExists && PromptHasAction(prompt, Action::Overwrite))
                return Answer{.action = Action::Overwrite};
            if (count == 1u && isCopyConsent(prompt) && task._perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u &&
                hasBytes(localIo, oldDestination, oldBody))
                return Answer{.action = refusal};
            return std::nullopt;
        });
        if (! summary)
            return reject(L"the staged writer must ask after a private stage proves loss and before replacing the old destination");
        const auto expectedStatus = refusal == Action::Skip ? S_FALSE : HRESULT_FROM_WIN32(ERROR_CANCELLED);
        const auto& results       = state.completedTasks.at(stagedScope.tasks.back()).sourceItemResults;
        if (summary->resultHr != expectedStatus || summary->publishedItemCount != 0u || summary->completedWorkItemCount != 0u ||
            summary->skippedWorkItemCount != (refusal == Action::Skip ? 1u : 0u) || summary->errorCount != 0u || summary->warningCount != 0u ||
            results.size() != 1u || ! results.front() || results.front()->publication != FileOperations::PublicationState::NotPublished ||
            results.front()->ownedStageDisposition != FileOperations::OwnedStageDisposition::Removed)
            return reject(
                std::format(L"declining staged metadata loss returned unexpected results or warnings [{}]", DescribeCrossProviderDiagnostics(*summary)));
        if (! hasBytes(localIo, oldDestination, oldBody) || ! hasBytes(localIo, extraSource, body) || ! hasBytes(localIo, extraZone, mark) ||
            ! hasBytes(localIo, extraStream, notes) ||
            ListCrossProviderChildNames(state.fsLocal.get(), destinationFolder.native()) != std::vector<std::wstring>{extraSource.filename().native()})
            return reject(L"declining staged metadata loss changed an original or left a stage behind");
    }

    AppendLog(L"Copy security metadata consent verified 50 matching copies, one wider-mask Skip and both staged refusals.");
    return true;
}

[[nodiscard]] bool RunFileOpsStagedMoveMetadataSkipChecks(SelfTestState& state)
{
    if (! RunFileOpsCopyMetadataConsentChecks(state))
        return false;

    using Action      = FolderWindow::FileOperationState::Task::ConflictAction;
    const auto reject = [](std::wstring_view reason)
    {
        AppendLog(std::format(L"Staged Move metadata Skip: {}", reason));
        return false;
    };
    auto* operations = state.fileOps;
    if (! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"the owned Local provider or File Operations engine is unavailable");
    const LoopbackShareStatus shareStatus = ProbeLoopbackShare(state.tempRoot);
    if (shareStatus == LoopbackShareStatus::Refused)
        return reject(L"the owned share alias was refused");
    if (shareStatus == LoopbackShareStatus::Unreachable)
    {
        AppendLog(L"Staged Move metadata Skip skipped because the owned loopback share is unreachable.");
        return true;
    }

    const auto root              = state.tempRoot / L"staged-move-metadata-skip";
    const auto sourceFolder      = root / L"source";
    const auto destinationFolder = root / L"destination";
    if (! RecreateEmptyDirectory(sourceFolder) || ! RecreateEmptyDirectory(destinationFolder))
        return reject(L"the owned folders are unavailable");
    const auto removeRoot               = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const auto source                   = sourceFolder / L"downloaded.bin";
    const auto zone                     = std::filesystem::path(source.native() + L":Zone.Identifier");
    const auto alternate                = std::filesystem::path(source.native() + L":notes");
    const auto destination              = destinationFolder / source.filename();
    constexpr std::string_view body     = "The incoming selected file.";
    constexpr std::string_view occupant = "The existing destination file.";
    constexpr std::string_view mark     = "[ZoneTransfer]\r\nZoneId=3\r\n";
    constexpr std::string_view notes    = "A separate source stream.";
    const auto localIo                  = state.fsLocal.query<IFileSystemIO>();
    if (! WriteFileTextFsIo(localIo, source, body) || ! WriteFileTextFsIo(localIo, destination, occupant))
        return reject(L"the source or existing destination could not be written");
    const auto supportsNamedStreams = OwnedFixtureSupportsNamedStreams(source);
    if (! supportsNamedStreams.has_value())
        return reject(L"could not read the owned source volume capabilities");
    if (! supportsNamedStreams.value())
    {
        AppendLog(L"Staged Move metadata Skip skipped because the owned sandbox volume does not support named streams.");
        return true;
    }
    if (! WriteFileTextFsIo(localIo, zone, mark) || ! WriteFileTextFsIo(localIo, alternate, notes))
        return reject(L"the source named streams could not be written");

    constexpr uint32_t kSensitiveFeatures = FILESYSTEM_METADATA_MOTW | FILESYSTEM_METADATA_ALTERNATE_STREAMS | FILESYSTEM_METADATA_EXTENDED_ATTRIBUTES;
    const std::wstring lossMask           = std::to_wstring(kSensitiveFeatures);
    const std::wstring extendedAttributes = std::to_wstring(FILESYSTEM_METADATA_EXTENDED_ATTRIBUTES);
    using Env                             = RedSalamander::TestSupport::ScopedEnvironmentVariable;
    const Env forceExtendedAttributes(L"REDSALAMANDER_FILEOPS_METADATA_FORCE_PRESENT_MASK", extendedAttributes);
    const Env failMetadataTransfer(L"REDSALAMANDER_FILEOPS_METADATA_FAIL_MASK", lossMask);
    CrossProviderCaseScope scope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;
    const auto summary                                        = RunCrossProviderTransferAnsweringConflict(state,
                                                                                                          operations,
                                                                                                          scope.tasks,
                                                                                                          state.fsLocal,
                                                                                                          state.fsLocal,
                                                                                                          {source},
                                                                                                          LoopbackShareAlias(destinationFolder),
                                                                                                          Action::Overwrite,
                                                                                                          FILESYSTEM_MOVE,
                                                                                                          nullptr,
                                                                                                          {},
                                                                                                          Action::Skip);
    if (! summary)
        return reject(L"the existing destination and the metadata-loss decision did not both complete");
    if (summary->resultHr != S_FALSE || summary->publishedItemCount != 0u || summary->errorCount != 0u)
        return reject(std::format(L"expected one skipped unpublished item. hr=0x{:08X} diagnostics=[{}]",
                                  static_cast<unsigned long>(summary->resultHr),
                                  DescribeCrossProviderDiagnostics(summary.value())));
    const auto& results = state.completedTasks.at(scope.tasks.back()).sourceItemResults;
    if (results.size() != 1u || ! results.front())
        return reject(L"the skipped item result is missing");
    const auto& result = results.front().value();
    if (result.completion != FileOperations::ItemCompletion::Skipped || result.publication != FileOperations::PublicationState::NotPublished ||
        result.sourceDisposition != FileOperations::SourceDisposition::Retained ||
        result.ownedStageDisposition != FileOperations::OwnedStageDisposition::Removed)
        return reject(std::format(L"unexpected item outcome completion={} publication={} source={} stage={}",
                                  static_cast<unsigned int>(result.completion),
                                  static_cast<unsigned int>(result.publication),
                                  static_cast<unsigned int>(result.sourceDisposition),
                                  static_cast<unsigned int>(result.ownedStageDisposition)));
    std::string sourceBytes;
    std::string zoneBytes;
    std::string alternateBytes;
    std::string destinationBytes;
    if (! ReadFileTextFsIo(localIo, source, sourceBytes) || sourceBytes != body || ! ReadFileTextFsIo(localIo, zone, zoneBytes) || zoneBytes != mark ||
        ! ReadFileTextFsIo(localIo, alternate, alternateBytes) || alternateBytes != notes || ! ReadFileTextFsIo(localIo, destination, destinationBytes) ||
        destinationBytes != occupant)
        return reject(L"Skip changed the original, its named streams, or the occupied destination");
    const auto entries = ListCrossProviderChildNames(state.fsLocal.get(), destinationFolder.native());
    if (entries != std::vector<std::wstring>{destination.filename().native()})
        return reject(L"the unpublished stage was left behind");

    AppendLog(L"One metadata-loss Skip retired the stage and preserved both file contents and both source streams. Extended attributes were simulated.");
    return true;
}

[[nodiscard]] bool RunFileOpsCombinedPreContentConsentChecks(SelfTestState& state)
{
    const auto reject = [](std::wstring_view reason)
    {
        AppendLog(std::format(L"Combined pre-content consent: {}", reason));
        return false;
    };
    auto* operations = state.fileOps;
    if (! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"the owned Local provider or File Operations engine is unavailable");

    const LoopbackShareStatus shareStatus = ProbeLoopbackShare(state.tempRoot);
    if (shareStatus == LoopbackShareStatus::Refused)
        return reject(L"the owned share alias was refused");
    if (shareStatus == LoopbackShareStatus::Unreachable)
    {
        AppendLog(L"Combined pre-content consent skipped because the owned loopback share is unreachable.");
        return true;
    }

    const auto root              = state.tempRoot / L"combined-pre-content-consent";
    const auto sourceFolder      = root / L"source";
    const auto destinationFolder = root / L"destination";
    if (! RecreateEmptyDirectory(sourceFolder) || ! RecreateEmptyDirectory(destinationFolder))
        return reject(L"the owned folders are unavailable");
    const auto removeRoot              = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const auto source                  = sourceFolder / L"selected.bin";
    const auto destination             = destinationFolder / source.filename();
    constexpr std::string_view payload = "Selected bytes for the metadata decision.";
    const auto localIo                 = state.fsLocal.query<IFileSystemIO>();
    if (! WriteFileTextFsIo(localIo, source, payload))
        return reject(L"the source could not be written");

    constexpr uint32_t loss = FILESYSTEM_METADATA_EFS | FILESYSTEM_METADATA_SPARSE;
    const std::wstring mask = std::format(L"0x{:X}", loss);
    const RedSalamander::TestSupport::ScopedEnvironmentVariable forceMetadata(L"REDSALAMANDER_FILEOPS_METADATA_FORCE_PRESENT_MASK", mask);
    const RedSalamander::TestSupport::ScopedEnvironmentVariable failMetadata(L"REDSALAMANDER_FILEOPS_METADATA_FAIL_MASK", mask);
    CrossProviderCaseScope scope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;
    using Action                                              = FolderWindow::FileOperationState::Task::ConflictAction;
    using Bucket                                              = FolderWindow::FileOperationState::Task::ConflictBucket;
    FileOperations::ConflictPromptTextFacts facts{};
    facts.bucket                    = static_cast<uint8_t>(Bucket::EfsPlaintextAndSparseInflation);
    const std::wstring sparse       = LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_SPARSE_INFLATION);
    facts.operation                 = FILESYSTEM_COPY;
    const std::wstring copyQuestion = FileOperations::BuildConflictPromptQuestion(facts);
    facts.operation                 = FILESYSTEM_MOVE;
    const std::wstring moveQuestion = FileOperations::BuildConflictPromptQuestion(facts);
    if (sparse.empty() || copyQuestion != LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_EFS_PLAINTEXT) + L" " + sparse ||
        moveQuestion != LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_EFS_MOVE_PLAINTEXT) + L" " + sparse ||
        FileOperations::FormatConflictActionLabel(Action::RetainSource, Bucket::EfsPlaintextAndSparseInflation, FILESYSTEM_MOVE) !=
            LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_BTN_COPY_KEEP_SOURCE))
        return reject(L"the question and Move actions must disclose both losses and source retention");

    const auto beforeDecision = [&]()
    {
        const auto prompt = TryGetConflictPromptCopy(operations->FindTask(scope.tasks.back()));
        std::error_code ec;
        return prompt && prompt->bucket == Bucket::EfsPlaintextAndSparseInflation && prompt->deferredConsent && prompt->defaultAction == Action::Cancel &&
               prompt->sourceIdentity.has_value() && PromptHasAction(prompt.value(), Action::Proceed) &&
               PromptHasAction(prompt.value(), Action::RetainSource) && ! std::filesystem::exists(destination, ec) && ! ec;
    };
    const auto started = std::chrono::steady_clock::now();
    const auto summary = RunCrossProviderTransferAnsweringConflict(state,
                                                                   operations,
                                                                   scope.tasks,
                                                                   state.fsLocal,
                                                                   state.fsLocal,
                                                                   {source},
                                                                   LoopbackShareAlias(destinationFolder),
                                                                   Action::RetainSource,
                                                                   FILESYSTEM_MOVE,
                                                                   nullptr,
                                                                   beforeDecision);
    if (! summary || summary->resultHr != S_FALSE || summary->publishedItemCount != 1u || summary->errorCount != 0u)
        return reject(L"one combined decision did not publish a copy with its source kept");

    const auto& results = state.completedTasks.at(scope.tasks.back()).sourceItemResults;
    if (results.size() != 1u || ! results.front() || results.front()->publication != FileOperations::PublicationState::Published ||
        results.front()->sourceDisposition != FileOperations::SourceDisposition::Retained)
        return reject(L"the typed result did not preserve publication and retention");
    std::string original;
    std::string published;
    if (! ReadFileTextFsIo(localIo, source, original) || original != payload || ! ReadFileTextFsIo(localIo, destination, published) || published != payload)
        return reject(L"the source or destination content is incorrect");

    Debug::Perf::Emit(L"FileOps.SelfTest.CombinedPreContentConsent", L"move kept source", Debug::Perf::ElapsedUs(started), loss, 1u, S_OK);
    AppendLog(L"One pre-content decision covered both EFS and sparse allocation. Move published the copy and kept the source.");
    return true;
}

[[nodiscard]] bool RunFileOpsVerifyAvailabilityChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"XP-04 verification availability: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! state.fsDummy || ! state.infoDummy || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local/Dummy providers or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    constexpr std::string_view kDummyDefault =
        R"json({"maxChildrenPerDirectory":0,"maxDepth":10,"seed":42,"latencyMs":0,"streamChunkLatencyMs":0,"virtualSpeedLimit":"0"})json";
    constexpr std::string_view kDummyWithoutProof =
        R"json({"maxChildrenPerDirectory":0,"maxDepth":10,"seed":42,"latencyMs":0,"streamChunkLatencyMs":0,"virtualSpeedLimit":"0","writerProof":false})json";
    const auto restoreDummy          = wil::scope_exit([&]() noexcept { static_cast<void>(SetPluginConfiguration(state.infoDummy.get(), kDummyDefault)); });
    const std::filesystem::path root = state.tempRoot / L"xp04-verify-availability";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const auto source     = root / L"payload.bin";
    if (! WriteFilledTestFile(source, 32'771u, 0x6Du))
        return reject(L"local source unavailable");
    CrossProviderCaseScope scope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = true;

    // 1. No proof at all (an identity-less destination without a writer digest), Verify on, no
    //    confirmation: the copy publishes; verification is simply not requested.
    if (! SetPluginConfiguration(state.infoDummy.get(), kDummyWithoutProof))
        return reject(L"Dummy could not drop its writer proof");
    const std::wstring withoutProof = L"/xp04/without-proof";
    if (! EnsureDummyFolderExists(state.fsDummy.get(), L"/xp04") || ! EnsureDummyFolderExists(state.fsDummy.get(), withoutProof))
        return reject(L"Dummy destination unavailable");
    const auto unproved = RunCrossProviderTransfer(state, operations, scope.tasks, state.fsDummy, {source}, std::filesystem::path(withoutProof), false);
    if (! unproved.has_value() || unproved->resultHr != S_OK || unproved->errorCount != 0u || unproved->verifiedItemCount != 0u ||
        std::ranges::any_of(unproved->issueDiagnostics, [](const auto& issue) noexcept {
        return issue.category == L"bridge.stage.authorityUnavailable" || issue.category == L"bridge.verification.unavailable";
    }))
        return reject(std::format(L"Verify on a destination without any proof refused to publish: hr=0x{:08X} errors={} verified={} diagnostics=[{}]",
                                  unproved.has_value() ? static_cast<unsigned long>(unproved->resultHr) : 0ul,
                                  unproved.has_value() ? unproved->errorCount : 0ul,
                                  unproved.has_value() ? unproved->verifiedItemCount : 0ul,
                                  unproved.has_value() ? DescribeCrossProviderDiagnostics(unproved.value()) : std::wstring{}));

    // 2. A writer that proves its digest, behind the confirmation: Verify stays on and the item is verified.
    if (! SetPluginConfiguration(state.infoDummy.get(), kDummyDefault))
        return reject(L"Dummy could not restore its writer proof");
    const std::wstring withProof = L"/xp04/with-proof";
    if (! EnsureDummyFolderExists(state.fsDummy.get(), withProof))
        return reject(L"Dummy proof destination unavailable");
    const auto proved = RunCrossProviderTransfer(state, operations, scope.tasks, state.fsDummy, {source}, std::filesystem::path(withProof), true);
    if (! proved.has_value() || proved->resultHr != S_OK || proved->verifiedItemCount != 1u)
        return reject(std::format(L"a writer-digest destination lost Verify at the confirmation: hr=0x{:08X} verified={} diagnostics=[{}]",
                                  proved.has_value() ? static_cast<unsigned long>(proved->resultHr) : 0ul,
                                  proved.has_value() ? proved->verifiedItemCount : 0ul,
                                  proved.has_value() ? DescribeCrossProviderDiagnostics(proved.value()) : std::wstring{}));
    Debug::Perf::Emit(L"FileOps.SelfTest.VerifyAvailability", L"no-proof=copied-unverified;writer-digest=verified-after-confirmation", 0u, 2u, 0u, S_OK);
    return true;
}

[[nodiscard]] SelfTest::SelfTestCaseResult RunFileOpsCrossRootLocalCopyChecks(SelfTestState& state,
                                                                              std::optional<LoopbackShareStatus> probeOverride = std::nullopt) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept -> SelfTest::SelfTestCaseResult
    {
        AppendLog(std::format(L"XP-09 cross-root Local Copy: {}", reason));
        return {.status = SelfTest::SelfTestCaseResult::Status::failed, .reason = std::wstring(reason)};
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local provider or initial worker quiet point unavailable");
    // Test-only injection exercises the actual result path without creating or exposing a share.
    const LoopbackShareStatus uncStatus = probeOverride.has_value() ? probeOverride.value() : ProbeLoopbackShare(state.tempRoot);
    if (uncStatus == LoopbackShareStatus::Refused)
        return reject(L"the sandbox guard refused the loopback administrative-share alias of the case root");
    if (uncStatus == LoopbackShareStatus::Unreachable)
    {
        AppendLog(L"XP-09 cross-root Local Copy: the loopback administrative share is not reachable; environment-gated case skipped.");
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = L"Loopback administrative share is unreachable; no cross-root qualification."};
    }
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    const std::filesystem::path root = state.tempRoot / L"xp09-cross-root";
    if (! RecreateEmptyDirectory(root / L"src") || ! RecreateEmptyDirectory(root / L"dst"))
        return reject(L"case root unavailable");
    const auto removeRoot                   = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::filesystem::path source      = root / L"src" / L"cross-root.bin";
    const std::filesystem::path destination = LoopbackShareAlias(root / L"dst");
    if (! WriteFilledTestFile(source, 96u * 1024u + 5u, 0x4Bu))
        return reject(L"local source unavailable");
    FileOperations::QualifiedEndpoint sourceEndpoint{};
    FileOperations::QualifiedEndpoint destinationEndpoint{};
    if (! FileOperations::TryQualifyEndpointForSelfTest(
            state.fsLocal, source.native(), FILESYSTEM_COPY, L"builtin/file-system", L"host/default", sourceEndpoint) ||
        ! FileOperations::TryQualifyEndpointForSelfTest(
            state.fsLocal, destination.native(), FILESYSTEM_COPY, L"builtin/file-system", L"host/default", destinationEndpoint) ||
        sourceEndpoint.rootId.empty() || sourceEndpoint.rootId == destinationEndpoint.rootId)
        return reject(L"the volume and its share alias must qualify as two roots of the Local provider");

    CrossProviderCaseScope scope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;
    // Same plugin and instance context: no destination file system, the provider's own CopyItem route.
    const auto summary = RunCrossProviderTransfer(state, operations, scope.tasks, wil::com_ptr<IFileSystem>{}, {source}, destination, false);
    if (! summary.has_value())
        return reject(L"the cross-root Copy returned no terminal result; see the transfer trace");
    if (summary->resultHr != S_OK || summary->publishedItemCount != 1u)
        return reject(std::format(L"the cross-root Copy did not publish (hr=0x{:08X})", static_cast<unsigned long>(summary->resultHr)));
    const auto info = state.completedTasks.find(scope.tasks.back());
    std::string copied;
    std::string expected;
    const bool read = ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), root / L"dst" / L"cross-root.bin", copied) &&
                      ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), source, expected);
    if (info == state.completedTasks.end() || info->second.bridgeFileAdmissionCount != 0u || ! read || copied != expected)
        return reject(std::format(L"the Copy did not run the provider route with exact bytes (bridgeAdmissions={} read={})",
                                  info == state.completedTasks.end() ? 0u : info->second.bridgeFileAdmissionCount,
                                  read));
    return {.status = SelfTest::SelfTestCaseResult::Status::passed};
}

// Use the real archive reader and File Operations bridge, rather than a second stream-copy
// implementation. Each destination is owned by this case; the UNC spelling aliases only its sandbox.
[[nodiscard]] SelfTest::SelfTestCaseResult RunFileOpsArchiveNestedCopyChecks(SelfTestState& state, bool network) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept -> SelfTest::SelfTestCaseResult
    {
        AppendLog(std::format(L"Archive nested Copy: {}", reason));
        return {.status = SelfTest::SelfTestCaseResult::Status::failed, .reason = std::wstring(reason)};
    };
    auto* operations = TryGetFileOps(TryGetFolderWindow(state.mainWindow));
    if (! operations || ! state.fsLocal || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"Local provider or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    if (network)
    {
        const auto uncStatus = ProbeLoopbackShare(state.tempRoot);
        if (uncStatus == LoopbackShareStatus::Refused)
            return reject(L"sandbox guard refused the UNC alias");
        if (uncStatus == LoopbackShareStatus::Unreachable)
            return {.status = SelfTest::SelfTestCaseResult::Status::skipped, .reason = L"Loopback administrative share is unreachable; no SMB qualification."};
    }
    const std::filesystem::path root = state.tempRoot / (network ? L"archive-copy-unc" : L"archive-copy-local");
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto cleanup = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    std::error_code ec;
    const auto repository = Common::Testing::FindTestRepositoryRoot(ec);
    if (ec || repository.empty())
        return reject(L"fixture repository unavailable");
    const auto fixtures = repository / L"Plugins" / L"FileSystem7z" / L"Tests";
    for (const auto* name : {L"Tests.zip", L"Tests.7z"})
    {
        if (! std::filesystem::copy_file(fixtures / name, root / name, ec) || ec)
            return reject(std::format(L"archive fixture copy failed: {} ({})", name, ec.value()));
    }
    // Mount the first RAR volume only after all four siblings are inside the sandbox.
    for (unsigned int volume = 1u; volume <= 4u; ++volume)
    {
        const std::wstring name = std::format(L"test_read_format_rar_multivolume.part{:04}.rar", volume);
        if (! std::filesystem::copy_file(fixtures / L"MultipartRar" / name, root / name, ec) || ec)
            return reject(std::format(L"RAR volume fixture copy failed: {} ({})", name, ec.value()));
    }

    wil::unique_hmodule module;
    FARPROC createAddress = nullptr;
    if (FAILED(SelfTest::LoadPluginSelfTestExport(kPluginId7z, "RedSalamanderCreate", module, createAddress)) || ! createAddress)
        return reject(L"archive factory unavailable");
    wil::com_ptr<IFileSystem> archive;
    FactoryOptions factoryOptions{};
    factoryOptions.debugLevel = DEBUG_LEVEL_NONE;
    using CreateFn            = HRESULT(__stdcall*)(REFIID, const FactoryOptions*, IHost*, const wchar_t*, void**);
#pragma warning(push)
#pragma warning(disable : 4191) // The named plugin factory fixes the typed ABI.
    const HRESULT created =
        reinterpret_cast<CreateFn>(createAddress)(__uuidof(IFileSystem), &factoryOptions, GetHostServices(), kPluginId7z.data(), archive.put_void());
#pragma warning(pop)
    wil::com_ptr<IFileSystemInitialize> initialize;
    wil::com_ptr<IFileSystemIO> archiveIo;
    if (FAILED(created) || ! archive || ! archive.try_query_to(initialize.put()) || ! archive.try_query_to(archiveIo.put()))
        return reject(L"archive instance or reader interfaces unavailable");
    CrossProviderCaseScope scope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;

    struct ArchiveFixture
    {
        std::wstring_view name;
        std::wstring_view rootPath;
        std::wstring_view rootLeaf;
        uint64_t rootBytes;
        std::wstring_view nestedFolder;
        std::wstring_view nestedLeaf;
        uint64_t nestedBytes;
    };
    const std::array<ArchiveFixture, 3> archives = {{
        {L"Tests.zip", L"/Tests/README.txt", L"README.txt", 1521u, L"/Tests/folders with text", L"ascii.txt", 869u},
        {L"Tests.7z", L"/Tests/README.txt", L"README.txt", 1521u, L"/Tests/folders with text", L"ascii.txt", 869u},
        {L"test_read_format_rar_multivolume.part0001.rar", L"/LibarchiveAddingTest.html", L"LibarchiveAddingTest.html", 20111u, L"/testdir", L"test.txt", 20u},
    }};
    for (const auto& fixture : archives)
    {
        const auto name = fixture.name;
        if (initialize->Initialize((root / name).c_str(), nullptr) != S_OK)
            return reject(std::format(L"archive mount failed: {}", name));
        const std::wstring canonicalNested = std::format(L"{}/{}", fixture.nestedFolder, fixture.nestedLeaf);
        std::wstring backslashNested       = canonicalNested;
        std::replace(backslashNested.begin(), backslashNested.end(), L'/', L'\\');
        const std::array<std::filesystem::path, 4> sources = {
            fixture.rootPath,
            canonicalNested,
            std::filesystem::path(fixture.nestedFolder) / fixture.nestedLeaf, // Exact FolderView Windows join.
            backslashNested,
        };
        for (size_t index = 0u; index < sources.size(); ++index)
        {
            const auto destination = root / std::format(L"{}-{}", name, index);
            if (! RecreateEmptyDirectory(destination))
                return reject(L"destination unavailable");
            const auto providerDestination = network ? LoopbackShareAlias(destination) : destination;
            if (providerDestination.empty())
                return reject(L"destination alias refused");
            const std::wstring canonical = index == 0u ? std::wstring(fixture.rootPath) : canonicalNested;
            const std::wstring leaf      = std::wstring(index == 0u ? fixture.rootLeaf : fixture.nestedLeaf);
            std::string expected;
            if (! ReadFileTextFsIo(archiveIo, canonical, expected) || expected.size() != (index == 0u ? fixture.rootBytes : fixture.nestedBytes))
            {
                // Failure-only probe preserves the reader's HRESULT instead of hiding it behind
                // the shared whole-file helper's boolean result.
                wil::com_ptr<IFileReader> probe;
                const HRESULT openHr = archiveIo->CreateFileReader(canonical.c_str(), probe.put());
                uint64_t size        = 0u;
                const HRESULT sizeHr = probe ? probe->GetSize(&size) : E_POINTER;
                std::array<char, 16> bytes{};
                unsigned long read   = 0u;
                const HRESULT readHr = probe ? probe->Read(bytes.data(), static_cast<unsigned long>(bytes.size()), &read) : E_POINTER;
                return reject(std::format(L"canonical archive contents unavailable: archive={} path={} observed={} open=0x{:08X} sizeHr=0x{:08X} "
                                          L"size={} readHr=0x{:08X} read={}",
                                          name,
                                          canonical,
                                          expected.size(),
                                          static_cast<unsigned long>(openHr),
                                          static_cast<unsigned long>(sizeHr),
                                          size,
                                          static_cast<unsigned long>(readHr),
                                          read));
            }

            // Preparation must still reject invalid leaves, including a whole relative path passed
            // as a name. A correct source contract, rather than weakened validation, permits Copy.
            const auto sourceRoute      = FileSystemRouteContract::Query(archive.get(), sources[index].native(), FILESYSTEM_COPY, kPluginId7z);
            const auto destinationRoute = FileSystemRouteContract::Query(state.fsLocal.get(), providerDestination.native(), FILESYSTEM_COPY, kPluginIdLocal);
            if (! sourceRoute.snapshot.pathIdentity.has_value() || ! destinationRoute.snapshot.pathIdentity.has_value())
                return reject(L"source or destination path identity unavailable");
            for (const std::wstring_view invalidLeaf : {L"CON", L"trailing-dot.", LR"(folder\ascii.txt)", L"folder/ascii.txt"})
            {
                const auto invalid = FileSystemRouteContract::QueryChildNameContract(
                    state.fsLocal.get(), providerDestination.native(), invalidLeaf, FILESYSTEM_COPY, kPluginIdLocal);
                if (invalid.state != FileSystemRouteContract::QueryState::Available || invalid.nameStatus != FILESYSTEM_CHILD_NAME_INVALID ||
                    ! invalid.joinedPath.empty())
                    return reject(L"destination name validation was bypassed");
            }
            for (const std::wstring_view invalidLeaf : {L"CON", L"trailing-dot."})
            {
                FileOperations::TransferPlan rejected;
                rejected.sourceEndpoint.pathIdentity      = sourceRoute.snapshot.pathIdentity;
                rejected.destinationEndpoint.pathIdentity = destinationRoute.snapshot.pathIdentity;
                rejected.destinationEndpoint.pluginId     = kPluginIdLocal;
                rejected.destination.providerFolderPath   = providerDestination.native();
                rejected.selectedItems.push_back({.providerPath = std::format(L"/Tests/{}", invalidLeaf)});
                const FileOperations::FileOperationPlanGroup plans{std::move(rejected)};
                FolderWindow::FileOperationState::TransferDestinationNameFailure failure;
                const std::atomic<bool> cancelled{false};
                const HRESULT hr =
                    FolderWindow::FileOperationState::ValidateTransferDestinationNames(plans, state.fsLocal.get(), FILESYSTEM_COPY, {}, cancelled, failure);
                if (hr != HRESULT_FROM_WIN32(invalidLeaf == L"CON" ? ERROR_BAD_DEVICE : ERROR_INVALID_NAME) || failure.rejectedLeaf != invalidLeaf ||
                    failure.destinationFolder != providerDestination.native() ||
                    ! ListCrossProviderChildNames(state.fsLocal.get(), destination.native()).empty())
                    return reject(L"Preparing did not refuse the invalid leaf before mutation");
            }
            const auto started = std::chrono::steady_clock::now();
            const auto summary =
                RunCrossProviderTransferFrom(state, operations, scope.tasks, archive, state.fsLocal, {sources[index]}, providerDestination, false);
            std::string copied;
            const auto children = ListCrossProviderChildNames(state.fsLocal.get(), destination.native());
            if (! summary.has_value() || summary->resultHr != S_OK || summary->errorCount != 0u || summary->publishedItemCount != 1u ||
                ! ReadFileTextFsIo(state.fsLocal.query<IFileSystemIO>(), destination / leaf, copied) || copied != expected || children.size() != 1u ||
                children.front() != leaf)
                return reject(std::format(L"{} source '{}' did not publish exactly '{}' (hr=0x{:08X}, diagnostics=[{}])",
                                          name,
                                          sources[index].native(),
                                          leaf,
                                          summary.has_value() ? static_cast<unsigned long>(summary->resultHr) : 0ul,
                                          summary.has_value() ? DescribeCrossProviderDiagnostics(summary.value()) : std::wstring{}));
            Debug::Perf::Emit(L"FileOps.SelfTest.ArchiveNestedCopy",
                              std::format(L"target={};archive={};spelling={}", network ? L"unc" : L"local", name, index),
                              Debug::Perf::ElapsedUs(started),
                              expected.size(),
                              1u,
                              S_OK);
        }
    }
    return {.status = SelfTest::SelfTestCaseResult::Status::passed};
}

[[nodiscard]] bool RunFileOpsSizelessSourceNoteChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"XP-10 sizeless source: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! state.fsLocal || ! state.fsDummy || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner, Local/Dummy providers or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");

    // The source is a Dummy folder: the bridge opens a Dummy reader through IFileSystemIO, which the
    // self-test decorator wraps (a Local source opens its reader from a bound object instead).
    const std::filesystem::path root = state.tempRoot / L"xp10-sizeless-source";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case root unavailable");
    const auto removeRoot        = wil::scope_exit([&]() noexcept { static_cast<void>(SelfTest::RemoveAll(root)); });
    const std::wstring dummyRoot = L"/xp10-sizeless-source";
    if (! EnsureDummyFolderExists(state.fsDummy.get(), dummyRoot))
        return reject(L"Dummy source folder unavailable");
    std::vector<std::filesystem::path> sources;
    for (unsigned int index = 0u; index < 3u; ++index)
    {
        const std::wstring path = std::format(L"{}/listing-{}.bin", dummyRoot, index);
        if (! DummyWriteTextFile(state.fsDummy.get(), path, std::format("sizeless-source-{}", index), true))
            return reject(L"Dummy sources unavailable");
        sources.emplace_back(path);
    }

    CrossProviderCaseScope scope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;
    // Every source reader of this task reports that its size is unavailable, as a sizeless FTP server does.
    SetFileOpsBridgeFailNextSourceGetSizeForSelfTest(3u, HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED));
    static_cast<void>(TakeFileOpsBridgeFailNextSourceGetSizeAttemptsForSelfTest());
    const auto disarm            = wil::scope_exit([]() noexcept
    {
        SetFileOpsBridgeFailNextSourceGetSizeForSelfTest(0u);
        static_cast<void>(TakeFileOpsBridgeFailNextSourceGetSizeAttemptsForSelfTest());
    });
    const auto summary           = RunCrossProviderTransferFrom(state,
                                                                operations,
                                                                scope.tasks,
                                                                state.fsDummy,
                                                                state.fsLocal,
                                                                sources,
                                                                root,
                                                                false,
                                                                static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR));
    const unsigned long injected = TakeFileOpsBridgeFailNextSourceGetSizeAttemptsForSelfTest();
    if (! summary.has_value())
        return reject(L"the Dummy to Local Copy did not complete (or asked an unexpected question)");
    const auto count = [&](std::wstring_view category, FolderWindow::FileOperationState::DiagnosticSeverity severity) noexcept
    {
        return std::ranges::count_if(summary->issueDiagnostics,
                                     [&](const auto& issue) noexcept { return issue.category == category && issue.severity == severity; });
    };
    const auto fileErrors = count(L"bridge.integrity.sourceSizeUnknown", FolderWindow::FileOperationState::DiagnosticSeverity::Error);
    const auto serverNote = count(L"bridge.integrity.sourceSizeUnknown.server", FolderWindow::FileOperationState::DiagnosticSeverity::Info);
    const auto names      = ListCrossProviderChildNames(state.fsLocal.get(), root.native());
    if (injected != 3u || fileErrors != 3 || serverNote != 1 || summary->publishedItemCount != 0u || ! names.empty() || summary->errorCount < 3u)
        return reject(std::format(L"expected three per-file Errors, one server note and nothing published: injected={} errors={} notes={} published={} "
                                  L"names={} diagnostics=[{}]",
                                  injected,
                                  fileErrors,
                                  serverNote,
                                  summary->publishedItemCount,
                                  names.size(),
                                  DescribeCrossProviderDiagnostics(summary.value())));
    return true;
}
