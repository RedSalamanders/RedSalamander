// Exercise the normal Change Attributes worker on owned Local files.
[[nodiscard]] bool RunFileOpsChangeAttributesOutcomes(SelfTestState& state) noexcept
{
    using namespace RedSalamander::TestSupport;
    using namespace FileOperationsPopupInternal;
    using Info            = FolderWindow::InformationalTaskUpdate;
    using Report          = FolderWindow::ChangeAttributesReport;
    using Options         = FolderWindow::ChangeAttributesOptions;
    using AttributeChange = FolderWindow::AttributeChangeState;
    constexpr auto pane   = FolderWindow::Pane::Left;
    const auto reject     = [&](std::wstring_view reason) noexcept
    {
        state.retainTempRootOnFailure = true;
        AppendLog(std::format(L"I69 Change Attributes: {}", reason));
        return false;
    };
    auto* const folder     = TryGetFolderWindow(state.mainWindow);
    auto* const operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"the Local pane or idle worker was unavailable");
    ScopedWindowActivationBlocker activation;
    if (! ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! activation.Start())
        return reject(L"the no-activation guard was unavailable");
    const HWND foreground = GetForegroundWindow();
    std::array<wchar_t, MAX_PATH> volume{};
    std::array<wchar_t, MAX_PATH> filesystem{};
    DWORD volumeFlags = 0u;
    if (! GetVolumePathNameW(state.tempRoot.c_str(), volume.data(), static_cast<DWORD>(volume.size())) ||
        ! GetVolumeInformationW(volume.data(), nullptr, 0u, nullptr, nullptr, &volumeFlags, filesystem.data(), static_cast<DWORD>(filesystem.size())))
        return reject(L"the owned sandbox volume could not be identified");
    AppendLog(std::format(L"I69 Change Attributes: fixture volume={} filesystem={}", volume.data(), filesystem.data()));

    const std::wstring previousPlugin(folder->GetFileSystemPluginId(pane));
    const auto previousFolder = folder->GetCurrentPath(pane);
    const auto restorePane    = wil::scope_exit([&]() noexcept
    {
        folder->DebugSetNextChangeAttributesOptions(std::nullopt);
        folder->DismissPaneAlertOverlay(pane);
        if (previousPlugin != kPluginIdLocal)
            static_cast<void>(folder->SetFileSystemPluginForPane(pane, previousPlugin));
        if (previousFolder)
            folder->SetFolderPath(pane, *previousFolder);
    });
    if (previousPlugin != kPluginIdLocal && FAILED(folder->SetFileSystemPluginForPane(pane, kPluginIdLocal)))
        return reject(L"the fixture pane could not activate the real Local provider");
    ThroughputCaseScope scope(state, operations);
    auto& gate               = FolderWindowFileOperationsStateInternal::g_changeAttributesAfterFirstItemPausePoint;
    auto& restoreFault       = FolderWindowFileOperationsStateInternal::g_changeAttributesFailReadOnlyRestore;
    const auto collectChange = [&](uint64_t id = 0u) noexcept -> std::optional<Info>
    {
        std::vector<Info> updates;
        operations->CollectInformationalTasks(updates);
        const auto found = std::ranges::find_if(
            updates, [id](const Info& value) noexcept { return value.kind == Info::Kind::ChangeAttributes && (id == 0u || value.taskId == id); });
        return found == updates.end() ? std::nullopt : std::optional<Info>(*found);
    };
    const auto cleanupWorker = wil::scope_exit([&]() noexcept
    {
        if (const auto current = collectChange(); current && ! current->finished && current->changeAttributesStop)
            current->changeAttributesStop->request_stop();
        gate.Release();
        restoreFault.store(false, std::memory_order_release);
        const auto drained = PumpMessagesUntil(
            [&]() noexcept
        {
            const auto update = collectChange();
            return ! update || update->finished;
        },
            {.timeout = std::chrono::seconds(8), .operationName = L"I69 Change Attributes worker retirement"});
        if (drained.conditionMet)
        {
            if (const auto current = collectChange())
                operations->DismissInformationalTask(current->taskId);
        }
        else
            state.retainTempRootOnFailure = true;
    });

    const auto root   = state.tempRoot / L"i69-change-attributes";
    const auto select = [&](const std::filesystem::path& directory, const std::initializer_list<std::wstring_view> names) noexcept
    {
        folder->DismissPaneAlertOverlay(pane);
        folder->SetFolderPath(pane, directory);
        const auto ready = PumpMessagesUntil(
            [&]() noexcept
        {
            const auto current = folder->GetCurrentPath(pane);
            return current && NormalizePathForCompare(current->native()) == NormalizePathForCompare(directory.native()) &&
                   std::ranges::all_of(names, [&](std::wstring_view name) noexcept { return folder->DebugHasItemDisplayName(pane, name); });
        },
            {.timeout = std::chrono::seconds(8), .operationName = L"I69 Change Attributes fixture pane"});
        if (! ready.conditionMet)
        {
            AppendLog(ready.timeoutDiagnostic);
            return false;
        }
        folder->SetPaneSelectionByDisplayNamePredicate(
            pane, [&](std::wstring_view name) noexcept { return std::ranges::find(names, name) != names.end(); }, true);
        return folder->DebugGetSelectedCount(pane) == names.size();
    };
    const auto readBasic = [](const std::filesystem::path& path) noexcept -> std::optional<FILE_BASIC_INFO>
    {
        const wil::unique_hfile file(CreateFileW(MakeExtendedPathForSelfTest(path).c_str(),
                                                 FILE_READ_ATTRIBUTES,
                                                 FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                 nullptr,
                                                 OPEN_EXISTING,
                                                 FILE_FLAG_OPEN_REPARSE_POINT,
                                                 nullptr));
        FILE_BASIC_INFO info{};
        if (! file || ! GetFileInformationByHandleEx(file.get(), FileBasicInfo, &info, sizeof(info)))
            return std::nullopt;
        return info;
    };
    const auto run = [&](const Options& options) noexcept
    {
        folder->DebugSetNextChangeAttributesOptions(options);
        folder->CommandChangeAttributes(pane);
        folder->DebugSetNextChangeAttributesOptions(std::nullopt);
    };
    const auto waitForReport = [&]() noexcept -> std::optional<Report>
    {
        std::optional<Report> report;
        const auto done = PumpMessagesUntil(
            [&]() noexcept
        {
            report = folder->DebugGetLastChangeAttributesReport();
            return report.has_value();
        },
            {.timeout = std::chrono::seconds(10), .operationName = L"I69 Change Attributes report"});
        if (! done.conditionMet)
            AppendLog(done.timeoutDiagnostic);
        return report;
    };

    constexpr uint64_t fileBytes = 4099u;
    const auto cancelDir         = root / L"cancel";
    const auto first             = cancelDir / L"first.bin";
    const auto second            = cancelDir / L"second.bin";
    if (! RecreateEmptyDirectory(cancelDir) || ! WriteThroughputCorpusFile(first, fileBytes, 0x6981u) ||
        ! WriteThroughputCorpusFile(second, fileBytes, 0x6982u) || ! SetFileAttributesW(MakeExtendedPathForSelfTest(first).c_str(), FILE_ATTRIBUTE_ARCHIVE) ||
        ! SetFileAttributesW(MakeExtendedPathForSelfTest(second).c_str(), FILE_ATTRIBUTE_ARCHIVE) || ! select(cancelDir, {L"first.bin", L"second.bin"}))
        return reject(L"the two-file cancellation fixture could not be selected");
    const auto selected = folder->DebugGetPaneCommandTargetPathsForSelfTest(pane);
    if (selected.size() != 2u || ! ((selected[0] == first && selected[1] == second) || (selected[0] == second && selected[1] == first)) ||
        ! gate.ArmForSource(selected.front().native()))
        return reject(L"the exact first selected file could not be armed for the worker pause");
    Options change{};
    change.hidden = AttributeChange::Set;
    run(change);

    std::optional<Info> pending;
    const auto changed = PumpMessagesUntil(
        [&]() noexcept
    {
        pending = collectChange();
        return pending && gate.HasEnteredForTask(pending->taskId);
    },
        {.timeout = std::chrono::seconds(8), .operationName = L"I69 first real attribute write"});
    const auto firstAtPause  = readBasic(selected[0]);
    const auto secondAtPause = readBasic(selected[1]);
    if (! changed.conditionMet || ! pending || ! pending->changeAttributesStop || ! firstAtPause || ! secondAtPause ||
        firstAtPause->FileAttributes != (FILE_ATTRIBUTE_ARCHIVE | FILE_ATTRIBUTE_HIDDEN) || secondAtPause->FileAttributes != FILE_ATTRIBUTE_ARCHIVE)
        return reject(L"the first write did not leave exactly one selected file changed");

    operations->DebugEnsurePopupVisibleForSelfTest();
    const HWND popup = operations->GetPopupHwndForSelfTest();
    if (! popup)
        return reject(L"the real Change Attributes Cancel card was unavailable");
    static_cast<void>(DebugInvokeFileOperationsPopup(popup, {PopupHitTest::Kind::TaskCancel, pending->taskId}));
    if (! pending->changeAttributesStop->stop_requested())
        return reject(L"the real Cancel action did not stop the Change Attributes worker");
    gate.Release();

    constexpr HRESULT cancelHr = HRESULT_FROM_WIN32(ERROR_CANCELLED);
    const auto canceled        = waitForReport();
    const auto canceledCard    = collectChange(pending->taskId);
    const auto firstAfter      = readBasic(selected[0]);
    const auto secondAfter     = readBasic(selected[1]);
    const bool cancelDisk      = firstAfter && secondAfter && firstAfter->FileAttributes == firstAtPause->FileAttributes &&
                                 secondAfter->FileAttributes == secondAtPause->FileAttributes && ThroughputFileMatches(first, fileBytes, 0x6981u) &&
                                 ThroughputFileMatches(second, fileBytes, 0x6982u);
    AppendLog(std::format(L"I69 Change Attributes Cancel: changed='{}' untouched='{}' diskExact={} task=0x{:08X} report='{}'",
                          selected[0].filename().native(),
                          selected[1].filename().native(),
                          cancelDisk,
                          static_cast<uint32_t>(canceledCard ? canceledCard->resultHr : E_PENDING),
                          canceled ? canceled->summary : L"<missing>"));
    if (! cancelDisk || gate.HasTimedOut() || ! canceled || ! canceledCard || ! canceledCard->finished || canceledCard->resultHr != cancelHr ||
        canceledCard->changeAttributesPlannedItems != 2u || canceledCard->changeAttributesCompletedItems != 1u || canceled->progressTaskId != pending->taskId ||
        canceled->itemsProcessed != 1u || canceled->attributesChanged != 1u || canceled->timesChanged != 0u || canceled->streamsRemoved != 0u ||
        canceled->failures != 0u || canceled->summary != FormatStringResource(nullptr, IDS_FMT_CHANGE_ATTRIBUTES_REPORT, 1ull, 1ull, 0ull, 0ull) ||
        canceledCard->doneSummary != canceled->summary)
        return reject(L"the canceled result disagreed with the one changed file and one untouched file");
    operations->DismissInformationalTask(pending->taskId);

    const auto noopDir  = root / L"no-op";
    const auto noopFile = noopDir / L"already-archive.bin";
    if (! RecreateEmptyDirectory(noopDir) || ! WriteThroughputCorpusFile(noopFile, fileBytes, 0x6983u) ||
        ! SetFileAttributesW(MakeExtendedPathForSelfTest(noopFile).c_str(), FILE_ATTRIBUTE_ARCHIVE) || ! select(noopDir, {L"already-archive.bin"}))
        return reject(L"the already-set attribute fixture could not be selected");
    const auto noopBefore = readBasic(noopFile);
    Options noop{};
    noop.archive = AttributeChange::Set;
    run(noop);
    const auto noopReport = waitForReport();
    const auto noopAfter  = readBasic(noopFile);
    FolderView::AlertOverlayDebugSnapshot noopAlert{};
    const bool noopVisible     = folder->DebugGetPaneAlertSnapshot(pane, noopAlert) && noopAlert.visible;
    const bool metadataSame    = noopBefore && noopAfter && noopBefore->FileAttributes == noopAfter->FileAttributes &&
                                 noopBefore->CreationTime.QuadPart == noopAfter->CreationTime.QuadPart &&
                                 noopBefore->LastWriteTime.QuadPart == noopAfter->LastWriteTime.QuadPart &&
                                 noopBefore->ChangeTime.QuadPart == noopAfter->ChangeTime.QuadPart && ThroughputFileMatches(noopFile, fileBytes, 0x6983u);
    const bool noopCardPresent = noopReport && collectChange(noopReport->progressTaskId).has_value();
    AppendLog(std::format(L"I69 Change Attributes no-op: metadataSame={} alert={} card={} report='{}'",
                          metadataSame,
                          noopVisible,
                          noopCardPresent,
                          noopReport ? noopReport->summary : L"<missing>"));
    if (! metadataSame || ! noopReport || noopReport->progressTaskId == 0u || noopReport->itemsProcessed != 1u || noopReport->attributesChanged != 0u ||
        noopReport->timesChanged != 0u || noopReport->streamsRemoved != 0u || noopReport->failures != 0u || noopVisible || noopCardPresent)
        return reject(L"an already-satisfied option changed disk state or left user-facing feedback");

    if ((volumeFlags & FILE_NAMED_STREAMS) == 0u)
    {
        AppendLog(L"I69 Change Attributes: read-only restoration case skipped because the fixture volume has no named streams");
        return true;
    }

    const auto restoreDir                  = root / L"restore";
    const auto readOnly                    = restoreDir / L"readonly.bin";
    const auto extended                    = MakeExtendedPathForSelfTest(readOnly);
    const auto streamPath                  = extended + L":i69-fixture";
    constexpr std::string_view streamBytes = "I69 owned alternate stream";
    if (! RecreateEmptyDirectory(restoreDir) || ! WriteThroughputCorpusFile(readOnly, fileBytes, 0x6984u))
        return reject(L"the read-only stream fixture could not be written");
    {
        const wil::unique_hfile stream(CreateFileW(streamPath.c_str(), GENERIC_WRITE, FILE_SHARE_READ, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr));
        DWORD written = 0u;
        if (! stream || ! WriteFile(stream.get(), streamBytes.data(), static_cast<DWORD>(streamBytes.size()), &written, nullptr) ||
            written != static_cast<DWORD>(streamBytes.size()))
            return reject(L"could not create the real NTFS alternate stream");
    }
    if (! SetFileAttributesW(extended.c_str(), FILE_ATTRIBUTE_ARCHIVE | FILE_ATTRIBUTE_READONLY) || ! select(restoreDir, {L"readonly.bin"}))
        return reject(L"the original read-only file could not be selected");
    const auto restoreBefore = readBasic(readOnly);
    if (! restoreBefore || (restoreBefore->FileAttributes & FILE_ATTRIBUTE_READONLY) == 0u)
        return reject(L"the original read-only bit was unavailable");

    Options strip{};
    strip.removeAlternateDataStreams = true;
    restoreFault.store(true, std::memory_order_release);
    run(strip);
    const auto failure      = waitForReport();
    const auto failureCard  = failure ? collectChange(failure->progressTaskId) : std::nullopt;
    const auto restoreAfter = readBasic(readOnly);
    const wil::unique_hfile streamAfter(CreateFileW(streamPath.c_str(),
                                                    GENERIC_READ,
                                                    FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                    nullptr,
                                                    OPEN_EXISTING,
                                                    FILE_FLAG_OPEN_REPARSE_POINT,
                                                    nullptr));
    const bool streamRemoved = ! streamAfter && GetLastError() == ERROR_FILE_NOT_FOUND;
    const bool originalBytes = ThroughputFileMatches(readOnly, fileBytes, 0x6984u);
    FolderView::AlertOverlayDebugSnapshot warning{};
    const bool warned = folder->DebugGetPaneAlertSnapshot(pane, warning) && warning.visible && warning.severity == FolderView::OverlaySeverity::Warning;
    constexpr HRESULT restoreError = HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    const auto expectedWarning =
        FormatStringResource(nullptr, IDS_FMT_CHANGE_ATTRIBUTES_RESTORE_READONLY_FAILED, readOnly.native()) + L"\r\n\r\n" +
        FormatStringResource(nullptr, IDS_FMT_CHANGE_ATTRIBUTES_REPORT_FAILURE, 1ull, 0ull, 0ull, 1ull, 2ull, static_cast<unsigned long>(restoreError));
    const bool readOnlyWasLost = restoreAfter && restoreAfter->FileAttributes == (restoreBefore->FileAttributes & ~FILE_ATTRIBUTE_READONLY);
    AppendLog(std::format(L"I69 Change Attributes restore failure: streamRemoved={} baseBytes={} readOnlyWasLost={} failures={} "
                          L"firstError=0x{:08X} warning='{}'",
                          streamRemoved,
                          originalBytes,
                          readOnlyWasLost,
                          failure ? failure->failures : 0u,
                          static_cast<uint32_t>(failure ? failure->firstFailure : E_PENDING),
                          warning.message));
    if (restoreFault.load(std::memory_order_acquire) || ! streamRemoved || ! originalBytes || ! readOnlyWasLost || ! failure || failure->itemsProcessed != 1u ||
        failure->attributesChanged != 0u || failure->timesChanged != 0u || failure->streamsRemoved != 1u || failure->failures != 2u ||
        failure->firstFailure != restoreError || failure->firstReadOnlyRestoreFailure != readOnly || failure->summary != expectedWarning || ! failureCard ||
        ! failureCard->finished || failureCard->resultHr != restoreError || failureCard->doneSummary != expectedWarning || ! warned ||
        warning.hr != restoreError || warning.message != expectedWarning || GetForegroundWindow() != foreground)
        return reject(L"the restoration failure report or warning did not match the real stream and attribute state");
    return true;
}
