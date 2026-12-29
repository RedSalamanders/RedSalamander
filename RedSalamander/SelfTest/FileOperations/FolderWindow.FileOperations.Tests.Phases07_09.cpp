#if defined(FILEOPS_SELFTEST_INCLUDE_PHASE7)

case SelfTestState::Step::Phase7_WatcherChurn:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 60'000ull))
    {
        Fail(L"Phase7_WatcherChurn timed out.");
        return true;
    }

    if (state.stepState == 0)
    {
        state.watchDir = state.tempRoot / L"watch";
        if (! RecreateEmptyDirectory(state.watchDir))
        {
            Fail(L"Failed to reset watch directory.");
            return true;
        }

        state.directoryWatch.reset();
        const HRESULT hrQI = state.fsLocal->QueryInterface(__uuidof(IFileSystemDirectoryWatch), state.directoryWatch.put_void());
        if (FAILED(hrQI) || ! state.directoryWatch)
        {
            Fail(L"Local file system plugin does not expose IFileSystemDirectoryWatch.");
            return true;
        }

        state.directoryWatchCallback = std::make_unique<WatchCallback>();
        const HRESULT hrWatch        = state.directoryWatch->WatchDirectory(state.watchDir.c_str(), state.directoryWatchCallback.get(), nullptr);
        if (FAILED(hrWatch))
        {
            Fail(std::format(L"WatchDirectory failed: 0x{:08X}", static_cast<unsigned long>(hrWatch)));
            return true;
        }

        // Churn: create/rename/delete a bunch of files quickly.
        for (int i = 0; i < 200; ++i)
        {
            const std::filesystem::path p1 = state.watchDir / std::format(L"churn_{:04}.tmp", i);
            const std::filesystem::path p2 = state.watchDir / std::format(L"churn_{:04}.renamed", i);

            static_cast<void>(WriteTestFile(p1, 32));
            static_cast<void>(MoveFileExW(p1.c_str(), p2.c_str(), MOVEFILE_REPLACE_EXISTING));
            static_cast<void>(DeleteFileW(p2.c_str()));
        }

        state.markerTick = nowTick;
        state.stepState  = 1;
        return false;
    }

    auto* cb                     = static_cast<WatchCallback*>(state.directoryWatchCallback.get());
    const uint64_t callbackCount = cb ? cb->callbackCount.load(std::memory_order_relaxed) : 0ull;

    if (state.stepState == 1)
    {
        if (nowTick >= state.markerTick && (nowTick - state.markerTick) < 1000ull)
        {
            return false;
        }

        static_cast<void>(state.directoryWatch->UnwatchDirectory(state.watchDir.c_str()));
        state.watchCounter = cb ? cb->callbackCount.load(std::memory_order_relaxed) : 0ull;

        // After UnwatchDirectory returns, no further callbacks are allowed for that registration.
        for (int i = 0; i < 100; ++i)
        {
            const std::filesystem::path p1 = state.watchDir / std::format(L"postunwatch_{:04}.tmp", i);
            const std::filesystem::path p2 = state.watchDir / std::format(L"postunwatch_{:04}.renamed", i);

            static_cast<void>(WriteTestFile(p1, 32));
            static_cast<void>(MoveFileExW(p1.c_str(), p2.c_str(), MOVEFILE_REPLACE_EXISTING));
            static_cast<void>(DeleteFileW(p2.c_str()));
        }

        state.markerTick = nowTick;
        state.stepState  = 2;
        return false;
    }

    if (nowTick >= state.markerTick && (nowTick - state.markerTick) < 500ull)
    {
        return false;
    }

    if (callbackCount == 0)
    {
        Fail(L"Watcher churn did not produce any callbacks.");
        return true;
    }

    const uint64_t badSizeCount = cb ? cb->badNotificationSizeCount.load(std::memory_order_relaxed) : 0ull;
    if (badSizeCount != 0)
    {
        Fail(std::format(L"Watcher churn produced notifications with invalid sizeBytes (count={}).", badSizeCount));
        return true;
    }

    if (callbackCount != state.watchCounter)
    {
        Fail(std::format(L"Watcher received callbacks after UnwatchDirectory returned (before={} after={}).", state.watchCounter, callbackCount));
        return true;
    }

    wil::com_ptr<IFileSystemDirectoryWatch> dummyWatch;
    const HRESULT hrDummyWatch = state.fsDummy ? state.fsDummy->QueryInterface(__uuidof(IFileSystemDirectoryWatch), dummyWatch.put_void()) : E_NOINTERFACE;
    if (FAILED(hrDummyWatch) || ! dummyWatch)
    {
        Fail(std::format(L"Dummy filesystem does not expose IFileSystemDirectoryWatch (hr=0x{:08X}).", static_cast<unsigned long>(hrDummyWatch)));
        return true;
    }

    wil::com_ptr<IFileSystemIO> dummyIo;
    const HRESULT hrDummyIo = state.fsDummy->QueryInterface(IID_PPV_ARGS(dummyIo.addressof()));
    if (FAILED(hrDummyIo) || ! dummyIo)
    {
        Fail(std::format(L"Dummy filesystem does not expose IFileSystemIO for watch validation (hr=0x{:08X}).", static_cast<unsigned long>(hrDummyIo)));
        return true;
    }

    const std::wstring dummyWatchDir = std::format(L"/watch-selftest-{}", GetTickCount64());
    const std::wstring fileA         = std::format(L"{}/original.txt", dummyWatchDir);
    const std::wstring fileB         = std::format(L"{}/renamed.txt", dummyWatchDir);
    const std::wstring fileC         = std::format(L"{}/final.txt", dummyWatchDir);
    const auto cleanupDummyWatch     = wil::scope_exit([&]() noexcept
    {
        static_cast<void>(dummyWatch->UnwatchDirectory(dummyWatchDir.c_str()));
        static_cast<void>(state.fsDummy->DeleteItem(
            dummyWatchDir.c_str(), static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR), nullptr, nullptr, nullptr));
    });

    if (! EnsureDummyFolderExists(state.fsDummy.get(), dummyWatchDir))
    {
        Fail(L"Dummy watcher regression: failed to create watch directory.");
        return true;
    }

    {
        wil::com_ptr<IFileWriter> writer;
        const HRESULT hrWriter = dummyIo->CreateFileWriter(fileA.c_str(), FILESYSTEM_FLAG_NONE, writer.put());
        if (FAILED(hrWriter) || ! writer)
        {
            Fail(std::format(L"Dummy watcher regression: CreateFileWriter failed (hr=0x{:08X}).", static_cast<unsigned long>(hrWriter)));
            return true;
        }

        static constexpr char kDummyText[] = "watch";
        unsigned long written              = 0;
        const HRESULT hrWrite              = writer->Write(kDummyText, static_cast<unsigned long>(sizeof(kDummyText) - 1u), &written);
        if (FAILED(hrWrite) || written != (sizeof(kDummyText) - 1u) || FAILED(writer->Commit()))
        {
            Fail(std::format(L"Dummy watcher regression: failed to seed file (write hr=0x{:08X} written={}).", static_cast<unsigned long>(hrWrite), written));
            return true;
        }
    }

    DummyReentrantWatchCallback callbackA{};
    callbackA.watch       = dummyWatch.get();
    callbackA.watchedPath = dummyWatchDir;

    const HRESULT hrWatchA         = dummyWatch->WatchDirectory(dummyWatchDir.c_str(), &callbackA, nullptr);
    const HRESULT hrDuplicateWatch = dummyWatch->WatchDirectory(dummyWatchDir.c_str(), &callbackA, nullptr);
    if (FAILED(hrWatchA))
    {
        Fail(std::format(L"Dummy watcher regression: WatchDirectory failed (hr=0x{:08X}).", static_cast<unsigned long>(hrWatchA)));
        return true;
    }
    if (hrDuplicateWatch != HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS))
    {
        Fail(std::format(L"Dummy watcher regression: duplicate WatchDirectory should return ERROR_ALREADY_EXISTS, got 0x{:08X}.",
                         static_cast<unsigned long>(hrDuplicateWatch)));
        return true;
    }

    const HRESULT hrRename1 = state.fsDummy->RenameItem(fileA.c_str(), fileB.c_str(), FILESYSTEM_FLAG_NONE, nullptr, nullptr, nullptr);
    if (FAILED(hrRename1))
    {
        Fail(std::format(L"Dummy watcher regression: first RenameItem failed (hr=0x{:08X}).", static_cast<unsigned long>(hrRename1)));
        return true;
    }

    if (callbackA.callbackCount.load(std::memory_order_acquire) != 1u)
    {
        Fail(std::format(L"Dummy watcher regression: reentrant watcher expected exactly one callback, got {}.",
                         callbackA.callbackCount.load(std::memory_order_acquire)));
        return true;
    }
    if (FAILED(callbackA.unwatchHr.load(std::memory_order_acquire)))
    {
        Fail(std::format(L"Dummy watcher regression: reentrant UnwatchDirectory failed (hr=0x{:08X}).",
                         static_cast<unsigned long>(callbackA.unwatchHr.load(std::memory_order_acquire))));
        return true;
    }
    if (callbackA.renamedOldCount.load(std::memory_order_acquire) == 0u || callbackA.renamedNewCount.load(std::memory_order_acquire) == 0u)
    {
        Fail(L"Dummy watcher regression: reentrant watcher did not receive rename old/new notifications.");
        return true;
    }

    const uint64_t callbackACountBefore = callbackA.callbackCount.load(std::memory_order_acquire);

    const HRESULT hrRename2 = state.fsDummy->RenameItem(fileB.c_str(), fileC.c_str(), FILESYSTEM_FLAG_NONE, nullptr, nullptr, nullptr);
    if (FAILED(hrRename2))
    {
        Fail(std::format(L"Dummy watcher regression: second RenameItem failed (hr=0x{:08X}).", static_cast<unsigned long>(hrRename2)));
        return true;
    }

    if (callbackA.callbackCount.load(std::memory_order_acquire) != callbackACountBefore)
    {
        Fail(L"Dummy watcher regression: reentrant watcher received callbacks after UnwatchDirectory returned.");
        return true;
    }

    NextStep(state, SelfTestState::Step::Phase7_CacheBorrowNoWatchInvalidation);
    return false;
}
case SelfTestState::Step::Phase7_CacheBorrowNoWatchInvalidation:
{
    const ULONGLONG nowTick                  = GetTickCount64();
    const std::filesystem::path phaseRoot    = state.tempRoot / L"phase7-cache-nowatch";
    const std::filesystem::path sourceParent = phaseRoot / L"source";
    const std::filesystem::path sourceChild  = sourceParent / L"child";
    const std::filesystem::path sourceFile   = sourceChild / L"payload.txt";
    const std::filesystem::path movedParent  = phaseRoot / L"renamed";
    const std::filesystem::path movedChild   = movedParent / L"child";
    DirectoryInfoCache& cache                = DirectoryInfoCache::GetInstance();

    if (HasTimedOut(state, nowTick, 10'000ull))
    {
        Fail(L"Phase7_CacheBorrowNoWatchInvalidation timed out.");
        return true;
    }

    if (state.stepState == 0)
    {
        cache.RegisterProvider(state.fsLocal.get(), kPluginIdLocal, L"file", {});

        if (! RecreateEmptyDirectory(phaseRoot))
        {
            Fail(L"Phase7_CacheBorrowNoWatchInvalidation failed to recreate root.");
            return true;
        }

        std::error_code ec;
        std::filesystem::create_directories(sourceChild, ec);
        if (ec || ! WriteTestFile(sourceFile, 64))
        {
            Fail(std::format(L"Phase7_CacheBorrowNoWatchInvalidation failed to seed source tree (ec={}).", ec.value()));
            return true;
        }

        auto initialBorrow = cache.BorrowDirectoryInfo(state.fsLocal.get(), sourceChild, DirectoryInfoCache::BorrowMode::AllowEnumerate);
        if (FAILED(initialBorrow.Status()) || ! initialBorrow.Get())
        {
            Fail(std::format(L"Phase7_CacheBorrowNoWatchInvalidation failed to enumerate cached folder (hr=0x{:08X}).",
                             static_cast<unsigned long>(initialBorrow.Status())));
            return true;
        }

        if (cache.IsFolderWatched(state.fsLocal.get(), sourceChild))
        {
            Fail(L"Phase7_CacheBorrowNoWatchInvalidation unexpectedly started a watcher for a cache-only folder.");
            return true;
        }

        if (! MoveFileExW(sourceParent.c_str(), movedParent.c_str(), MOVEFILE_REPLACE_EXISTING))
        {
            Fail(std::format(L"Phase7_CacheBorrowNoWatchInvalidation failed to rename ancestor directory (lastError={}).", GetLastError()));
            return true;
        }

        cache.NotifyPathMoved(state.fsLocal.get(), sourceParent, movedParent);

        auto staleBorrow = cache.BorrowDirectoryInfo(state.fsLocal.get(), sourceChild, DirectoryInfoCache::BorrowMode::AllowEnumerate);
        if (SUCCEEDED(staleBorrow.Status()) || staleBorrow.Get())
        {
            Fail(std::format(L"Phase7_CacheBorrowNoWatchInvalidation returned a clean snapshot for the old path after routed move (hr=0x{:08X}).",
                             static_cast<unsigned long>(staleBorrow.Status())));
            return true;
        }

        auto movedBorrow = cache.BorrowDirectoryInfo(state.fsLocal.get(), movedChild, DirectoryInfoCache::BorrowMode::AllowEnumerate);
        if (FAILED(movedBorrow.Status()) || ! movedBorrow.Get())
        {
            Fail(std::format(L"Phase7_CacheBorrowNoWatchInvalidation failed to enumerate moved folder (hr=0x{:08X}).",
                             static_cast<unsigned long>(movedBorrow.Status())));
            return true;
        }

        if (cache.IsFolderWatched(state.fsLocal.get(), movedChild))
        {
            Fail(L"Phase7_CacheBorrowNoWatchInvalidation unexpectedly watched the moved folder after a direct borrow.");
            return true;
        }

        std::filesystem::remove_all(movedParent, ec);
        if (ec)
        {
            Fail(std::format(L"Phase7_CacheBorrowNoWatchInvalidation failed to delete moved ancestor (ec={}).", ec.value()));
            return true;
        }

        cache.NotifyPathDeleted(state.fsLocal.get(), movedParent);

        auto deletedBorrow = cache.BorrowDirectoryInfo(state.fsLocal.get(), movedChild, DirectoryInfoCache::BorrowMode::AllowEnumerate);
        if (SUCCEEDED(deletedBorrow.Status()) || deletedBorrow.Get())
        {
            Fail(std::format(L"Phase7_CacheBorrowNoWatchInvalidation returned a clean snapshot after routed delete (hr=0x{:08X}).",
                             static_cast<unsigned long>(deletedBorrow.Status())));
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase7_CrossPaneVisibleRefreshLocal);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase7_CrossPaneVisibleRefreshLocal:
{
    const ULONGLONG nowTick                  = GetTickCount64();
    const std::filesystem::path phaseRoot    = state.tempRoot / L"phase7-visible-local";
    const std::filesystem::path steadyFile   = phaseRoot / L"steady.txt";
    const std::filesystem::path renameSource = phaseRoot / L"rename-me.txt";
    const std::filesystem::path renameTarget = phaseRoot / L"renamed.txt";
    const std::filesystem::path newFile      = phaseRoot / L"new.txt";

    if (HasTimedOut(state, nowTick, 45'000ull))
    {
        const auto leftPath  = state.folderWindow ? state.folderWindow->GetCurrentPath(FolderWindow::Pane::Left) : std::nullopt;
        const auto rightPath = state.folderWindow ? state.folderWindow->GetCurrentPath(FolderWindow::Pane::Right) : std::nullopt;
        std::error_code sourceEc;
        std::error_code targetEc;
        const bool sourceExists = std::filesystem::exists(renameSource, sourceEc);
        const bool targetExists = std::filesystem::exists(renameTarget, targetEc);
        Fail(std::format(
            L"Phase7_CrossPaneVisibleRefreshLocal timed out. stepState={} leftPath='{}' rightPath='{}' leftSteady={} rightSteady={} leftRenameSrc={} "
            L"rightRenameSrc={} leftRenameDst={} rightRenameDst={} leftNew={} rightNew={} sourceExists={} targetExists={} sourceEc={} targetEc={}",
            state.stepState,
            leftPath.has_value() ? leftPath->wstring() : L"<null>",
            rightPath.has_value() ? rightPath->wstring() : L"<null>",
            state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"steady.txt"),
            state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"steady.txt"),
            state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"rename-me.txt"),
            state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"rename-me.txt"),
            state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"renamed.txt"),
            state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"renamed.txt"),
            state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"new.txt"),
            state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"new.txt"),
            sourceExists,
            targetExists,
            sourceEc.value(),
            targetEc.value()));
        return true;
    }

    if (state.stepState == 0)
    {
        const HRESULT leftHr  = state.folderWindow->SetFileSystemPluginForPane(FolderWindow::Pane::Left, kPluginIdLocal);
        const HRESULT rightHr = state.folderWindow->SetFileSystemPluginForPane(FolderWindow::Pane::Right, kPluginIdLocal);
        if (FAILED(leftHr) || FAILED(rightHr))
        {
            Fail(std::format(L"Phase7_CrossPaneVisibleRefreshLocal failed to switch panes to local plugin (left=0x{:08X} right=0x{:08X}).",
                             static_cast<unsigned long>(leftHr),
                             static_cast<unsigned long>(rightHr)));
            return true;
        }

        if (! RecreateEmptyDirectory(phaseRoot) || ! WriteTestFile(steadyFile, 64) || ! WriteTestFile(renameSource, 64))
        {
            Fail(L"Phase7_CrossPaneVisibleRefreshLocal failed to seed test directory.");
            return true;
        }

        state.folderWindow->SetFolderPath(FolderWindow::Pane::Left, phaseRoot);
        state.folderWindow->SetFolderPath(FolderWindow::Pane::Right, phaseRoot);
        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        if (! CurrentPanePathEquals(state.folderWindow, FolderWindow::Pane::Left, phaseRoot) ||
            ! CurrentPanePathEquals(state.folderWindow, FolderWindow::Pane::Right, phaseRoot) ||
            ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"steady.txt") ||
            ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"steady.txt") ||
            ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"rename-me.txt") ||
            ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"rename-me.txt"))
        {
            return false;
        }

        if (! state.folderWindow->DebugFocusItemByDisplayName(FolderWindow::Pane::Left, L"steady.txt"))
        {
            return false;
        }

        if (! WriteTestFile(newFile, 37))
        {
            Fail(L"Phase7_CrossPaneVisibleRefreshLocal failed to create watched file.");
            return true;
        }

        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        if (! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"new.txt") ||
            ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"new.txt"))
        {
            return false;
        }

        if (! MoveFileExW(renameSource.c_str(), renameTarget.c_str(), MOVEFILE_REPLACE_EXISTING))
        {
            Fail(std::format(L"Phase7_CrossPaneVisibleRefreshLocal failed to rename watched file (lastError={}).", GetLastError()));
            return true;
        }

        state.stepState = 3;
        return false;
    }

    if (state.stepState == 3)
    {
        if (! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"renamed.txt") ||
            ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"renamed.txt") ||
            state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"rename-me.txt") ||
            state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"rename-me.txt"))
        {
            return false;
        }

        if (! DeleteFileW(newFile.c_str()))
        {
            Fail(std::format(L"Phase7_CrossPaneVisibleRefreshLocal failed to delete watched file (lastError={}).", GetLastError()));
            return true;
        }

        state.stepState = 4;
        return false;
    }

    if (state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"new.txt") ||
        state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"new.txt"))
    {
        return false;
    }

    NextStep(state, SelfTestState::Step::Phase7_CrossPaneVisibleRefreshDummy);
    return false;
}
case SelfTestState::Step::Phase7_CrossPaneVisibleRefreshDummy:
{
    const ULONGLONG nowTick                                = GetTickCount64();
    const std::wstring dummyFolder                         = std::format(L"/ui-sync-{}", state.runStartTick != 0 ? state.runStartTick : nowTick);
    const std::wstring dummyFile                           = std::format(L"{}/visible.txt", dummyFolder);
    const std::wstring dummyCopiesFolder                   = std::format(L"{}/copies", dummyFolder);
    const FileSystemPluginManager::PluginEntry* dummyEntry = FindLoadedPluginEntry(kPluginIdDummy);
    const std::wstring_view dummyShortId = dummyEntry && ! dummyEntry->shortId.empty() ? std::wstring_view(dummyEntry->shortId) : std::wstring_view(L"dummy");
    // Both panes show the (initially empty) destination folder of the host-routed Copy.
    const std::filesystem::path displayPath = MakePluginDisplayPath(dummyShortId, dummyCopiesFolder);

    if (HasTimedOut(state, nowTick, 45'000ull))
    {
        const auto leftPath       = state.folderWindow ? state.folderWindow->GetCurrentPath(FolderWindow::Pane::Left) : std::nullopt;
        const auto rightPath      = state.folderWindow ? state.folderWindow->GetCurrentPath(FolderWindow::Pane::Right) : std::nullopt;
        const auto completionIt   = state.taskA.has_value() ? state.completedTasks.find(state.taskA.value()) : state.completedTasks.end();
        const bool taskCompleted  = completionIt != state.completedTasks.end();
        const HRESULT completedHr = taskCompleted ? completionIt->second.hr : E_PENDING;
        Fail(std::format(L"Phase7_CrossPaneVisibleRefreshDummy timed out. stepState={} leftPath='{}' rightPath='{}' leftVisible={} rightVisible={} "
                         L"taskStarted={} taskCompleted={} taskHr=0x{:08X}",
                         state.stepState,
                         leftPath.has_value() ? leftPath->wstring() : L"<null>",
                         rightPath.has_value() ? rightPath->wstring() : L"<null>",
                         state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"visible.txt"),
                         state.folderWindow && state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"visible.txt"),
                         state.taskA.has_value(),
                         taskCompleted,
                         static_cast<unsigned long>(completedHr)));
        return true;
    }

    if (state.stepState == 0)
    {
        const HRESULT leftHr  = state.folderWindow->SetFileSystemPluginForPane(FolderWindow::Pane::Left, kPluginIdDummy);
        const HRESULT rightHr = state.folderWindow->SetFileSystemPluginForPane(FolderWindow::Pane::Right, kPluginIdDummy);
        if (FAILED(leftHr) || FAILED(rightHr))
        {
            Fail(std::format(L"Phase7_CrossPaneVisibleRefreshDummy failed to switch panes to dummy plugin (left=0x{:08X} right=0x{:08X}).",
                             static_cast<unsigned long>(leftHr),
                             static_cast<unsigned long>(rightHr)));
            return true;
        }

        static_cast<void>(state.fsDummy->DeleteItem(
            dummyFolder.c_str(), static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR), nullptr, nullptr, nullptr));
        if (! EnsureDummyFolderExists(state.fsDummy.get(), dummyFolder) || ! EnsureDummyFolderExists(state.fsDummy.get(), dummyCopiesFolder) ||
            ! DummyWriteTextFile(state.fsDummy.get(), dummyFile, "visible"))
        {
            Fail(L"Phase7_CrossPaneVisibleRefreshDummy failed to seed dummy folder.");
            return true;
        }

        state.taskA.reset();
        state.folderWindow->SetFolderPath(FolderWindow::Pane::Left, displayPath);
        state.folderWindow->SetFolderPath(FolderWindow::Pane::Right, displayPath);
        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        if (! CurrentPanePathEquals(state.folderWindow, FolderWindow::Pane::Left, displayPath) ||
            ! CurrentPanePathEquals(state.folderWindow, FolderWindow::Pane::Right, displayPath) ||
            state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"visible.txt") ||
            state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"visible.txt"))
        {
            return false;
        }

        // The Dummy provider admits Copy with dense result truth; Delete/Recycle are not advertised
        // and a Native Move without a receipt is Indeterminate by contract. A host-routed
        // same-provider Copy into the folder both panes show is the in-app mutation they must
        // observe: visible.txt appears in both.
        state.taskA = StartFileOperationAndGetId(state.fileOps,
                                                 FILESYSTEM_COPY,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsDummy,
                                                 {std::filesystem::path(dummyFile)},
                                                 std::filesystem::path(dummyCopiesFolder),
                                                 FILESYSTEM_FLAG_NONE,
                                                 false);
        if (! state.taskA.has_value())
        {
            Fail(L"Phase7_CrossPaneVisibleRefreshDummy failed to start dummy copy task.");
            return true;
        }

        state.stepState = 2;
        return false;
    }

    const auto it = state.taskA.has_value() ? state.completedTasks.find(state.taskA.value()) : state.completedTasks.end();
    if (it == state.completedTasks.end())
    {
        return false;
    }

    if (it->second.hr != S_OK)
    {
        Fail(std::format(L"Phase7_CrossPaneVisibleRefreshDummy copy task must complete with dense truth. hr=0x{:08X}",
                         static_cast<unsigned long>(it->second.hr)));
        return true;
    }

    if (! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"visible.txt") ||
        ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"visible.txt"))
    {
        return false;
    }

    static_cast<void>(state.fsDummy->DeleteItem(
        dummyFolder.c_str(), static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR), nullptr, nullptr, nullptr));
    NextStep(state, SelfTestState::Step::Phase7_CrossPaneRelocateLocal);
    return false;
}
case SelfTestState::Step::Phase7_CrossPaneRelocateLocal:
{
    const ULONGLONG nowTick                    = GetTickCount64();
    const std::filesystem::path phaseRoot      = state.tempRoot / L"phase7-relocate";
    const std::filesystem::path doomedFolder   = phaseRoot / L"victim";
    const std::filesystem::path currentFolder  = doomedFolder / L"child" / L"grand";
    const std::filesystem::path residentFile   = currentFolder / L"inside.txt";
    const std::filesystem::path unaffectedFile = phaseRoot / L"anchor.txt";

    if (HasTimedOut(state, nowTick, 45'000ull))
    {
        Fail(L"Phase7_CrossPaneRelocateLocal timed out.");
        return true;
    }

    if (state.stepState == 0)
    {
        const HRESULT leftHr  = state.folderWindow->SetFileSystemPluginForPane(FolderWindow::Pane::Left, kPluginIdLocal);
        const HRESULT rightHr = state.folderWindow->SetFileSystemPluginForPane(FolderWindow::Pane::Right, kPluginIdLocal);
        if (FAILED(leftHr) || FAILED(rightHr))
        {
            Fail(std::format(L"Phase7_CrossPaneRelocateLocal failed to switch panes to local plugin (left=0x{:08X} right=0x{:08X}).",
                             static_cast<unsigned long>(leftHr),
                             static_cast<unsigned long>(rightHr)));
            return true;
        }

        if (! RecreateEmptyDirectory(phaseRoot))
        {
            Fail(L"Phase7_CrossPaneRelocateLocal failed to recreate root.");
            return true;
        }

        std::error_code ec;
        std::filesystem::create_directories(currentFolder, ec);
        if (ec || ! WriteTestFile(residentFile, 32) || ! WriteTestFile(unaffectedFile, 32))
        {
            Fail(L"Phase7_CrossPaneRelocateLocal failed to seed subtree.");
            return true;
        }

        state.taskA.reset();
        state.folderWindow->SetFolderPath(FolderWindow::Pane::Left, currentFolder);
        state.folderWindow->SetFolderPath(FolderWindow::Pane::Right, phaseRoot);
        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        if (! CurrentPanePathEquals(state.folderWindow, FolderWindow::Pane::Left, currentFolder) ||
            ! CurrentPanePathEquals(state.folderWindow, FolderWindow::Pane::Right, phaseRoot) ||
            ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Left, L"inside.txt") ||
            ! state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"victim"))
        {
            return false;
        }

        const FileSystemFlags deleteFlags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR);
        state.taskA                       = StartFileOperationAndGetId(
            state.fileOps, FILESYSTEM_DELETE, FolderWindow::Pane::Right, std::nullopt, state.fsLocal, {doomedFolder}, {}, deleteFlags, false);
        if (! state.taskA.has_value())
        {
            Fail(L"Phase7_CrossPaneRelocateLocal failed to start subtree delete task.");
            return true;
        }

        state.stepState = 2;
        return false;
    }

    const auto it = state.taskA.has_value() ? state.completedTasks.find(state.taskA.value()) : state.completedTasks.end();
    if (it == state.completedTasks.end())
    {
        return false;
    }

    if (FAILED(it->second.hr))
    {
        Fail(std::format(L"Phase7_CrossPaneRelocateLocal delete task failed. hr=0x{:08X}", static_cast<unsigned long>(it->second.hr)));
        return true;
    }

    if (! CurrentPanePathEquals(state.folderWindow, FolderWindow::Pane::Left, phaseRoot) ||
        state.folderWindow->DebugHasItemDisplayName(FolderWindow::Pane::Right, L"victim"))
    {
        return false;
    }

    NextStep(state, SelfTestState::Step::Phase7_LargeDirectoryEnumeration);
    return false;
}
case SelfTestState::Step::Phase7_LargeDirectoryEnumeration:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 180'000ull))
    {
        Fail(L"Phase7_LargeDirectoryEnumeration timed out.");
        return true;
    }

    const std::filesystem::path enumDir = state.tempRoot / L"enum";
    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(enumDir))
        {
            Fail(L"Failed to reset enum directory.");
            return true;
        }

        // Force the enumeration code down the grow/trim paths by lowering caps.
        static_cast<void>(SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":1,"enumerationHardMaxBufferMiB":8})json"));

        // Create a lot of long-named files while staying under MAX_PATH even from deep worktrees.
        constexpr int kFileCount          = 4000;
        constexpr size_t kTargetPathChars = 240;
        constexpr size_t kMinPadChars     = 24;
        constexpr size_t kMaxPadChars     = 120;
        const size_t fixedPathChars       = (enumDir / L"e_0000_.txt").wstring().size();
        const size_t availablePadChars    = fixedPathChars < kTargetPathChars ? (kTargetPathChars - fixedPathChars) : kMinPadChars;
        const size_t padChars             = std::clamp(availablePadChars, kMinPadChars, kMaxPadChars);
        const std::wstring pad(padChars, L'x');
        for (int i = 0; i < kFileCount; ++i)
        {
            const std::filesystem::path file = enumDir / std::format(L"e_{:04}_{}.txt", i, pad);
            if (! WriteTestFile(file, 1))
            {
                Fail(L"Failed to create enum stress file.");
                return true;
            }
        }

        const std::filesystem::path unicodeA = enumDir / L"\u3053\u3093\u306b\u3061\u306f.txt"; // ã“ã‚“ã«ã¡ã¯.txt
        const std::filesystem::path unicodeB = enumDir / L"emoji_\U0001F600.txt";               // emoji_\U0001F600.txt
        if (! WriteTestFile(unicodeA, 1) || ! WriteTestFile(unicodeB, 1))
        {
            Fail(L"Failed to create enum Unicode stress files.");
            return true;
        }

        wil::com_ptr<IFilesInformation> files;
        const HRESULT hr = state.fsLocal->ReadDirectoryInfo(enumDir.c_str(), files.put());
        if (FAILED(hr))
        {
            Fail(std::format(L"ReadDirectoryInfo(enum) failed: 0x{:08X}", static_cast<unsigned long>(hr)));
            return true;
        }

        FileInfo* head = nullptr;
        if (FAILED(files->GetBuffer(&head)) || ! head)
        {
            Fail(L"ReadDirectoryInfo(enum) returned an empty buffer.");
            return true;
        }

        const std::wstring expectedA = unicodeA.filename().wstring();
        const std::wstring expectedB = unicodeB.filename().wstring();

        bool foundA = false;
        bool foundB = false;
        for (FileInfo* entry = head; entry;)
        {
            if (entry->FileNameSize >= sizeof(wchar_t))
            {
                const size_t charCount = entry->FileNameSize / sizeof(wchar_t);
                const std::wstring_view name(entry->FileName, charCount);
                if (name == expectedA)
                {
                    foundA = true;
                }
                else if (name == expectedB)
                {
                    foundB = true;
                }
            }

            if (foundA && foundB)
            {
                break;
            }

            if (entry->NextEntryOffset == 0)
            {
                break;
            }
            entry = reinterpret_cast<FileInfo*>(reinterpret_cast<unsigned char*>(entry) + entry->NextEntryOffset);
        }

        if (! foundA || ! foundB)
        {
            std::wstring missing;
            if (! foundA)
            {
                missing.append(L" ").append(expectedA);
            }
            if (! foundB)
            {
                missing.append(L" ").append(expectedB);
            }
            Fail(std::format(L"ReadDirectoryInfo(enum) missing Unicode entries:{}", missing));
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase7_ParallelCopyMoveKnobs);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase7_ParallelCopyMoveKnobs:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 300'000ull))
    {
        Fail(L"Phase7_ParallelCopyMoveKnobs timed out.");
        return true;
    }

    const std::array<unsigned, 3> concurrencies{1u, 4u, 8u};
    const std::filesystem::path srcDir   = state.tempRoot / L"copy-src";
    const std::filesystem::path dstDir   = state.tempRoot / L"copy-dst";
    constexpr uint64_t kPromptSpeedLimit = 64ull * 1024ull;

    size_t expectedCount = CountFiles(srcDir);
    if (expectedCount == 0)
    {
        if (! SeedCopyKnobSourceFiles(srcDir))
        {
            Fail(L"Failed to reseed copy-src for knob test.");
            return true;
        }

        expectedCount = CountFiles(srcDir);
    }

    if (expectedCount == 0)
    {
        Fail(L"No files found in copy-src for knob test.");
        return true;
    }

    if (state.stepState == 0)
    {
        state.copyKnobIndex      = 0;
        state.copyKnobRetryCount = 0;
        state.stepState          = 1;
    }

    if (state.stepState == 1)
    {
        if (state.copyKnobIndex >= concurrencies.size())
        {
            NextStep(state, SelfTestState::Step::Phase7_CopyMoveConcurrency16Perf);
            return false;
        }

        const unsigned conc                       = concurrencies[state.copyKnobIndex];
        state.copySpeedLimitCleared               = false;
        state.copyPromptValidated                 = false;
        state.copyKnobObservedPerCallShare        = false;
        state.copyKnobObservedActiveCalls         = 0;
        state.copyKnobObservedDesiredSpeedLimit   = 0;
        state.copyKnobObservedAppliedSpeedLimit   = 0;
        state.copyKnobObservedEffectiveSpeedLimit = 0;
        state.copyTaskStartTick                   = nowTick;

        const std::string config = std::format(
            R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":{},"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048}})json",
            conc);
        static_cast<void>(SetPluginConfiguration(state.infoLocal.get(), config));

        if (! RecreateEmptyDirectory(dstDir))
        {
            Fail(L"Failed to reset copy-dst directory for knob test.");
            return true;
        }

        std::vector<std::filesystem::path> sources = CollectFiles(srcDir, 512u);
        const FileSystemFlags flags =
            static_cast<FileSystemFlags>(FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY | FILESYSTEM_FLAG_CONTINUE_ON_ERROR);

        const uint64_t speedLimit = state.copyKnobRetryCount == 0 ? (512ull * 1024ull) : state.copyKnobRetryCount == 1 ? (128ull * 1024ull) : (64ull * 1024ull);
        // Publish the limit at admission; applying it after Start races fast workers.
        state.taskA = StartFileOperationAndGetId(state.fileOps,
                                                 FILESYSTEM_COPY,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsLocal,
                                                 std::move(sources),
                                                 dstDir,
                                                 flags,
                                                 false,
                                                 speedLimit);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start copy task for knob test.");
            return true;
        }

        state.stepState = 2;
        return false;
    }

    const unsigned conc                          = concurrencies[state.copyKnobIndex];
    FolderWindow::FileOperationState::Task* task = state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
    const bool completed                         = state.taskA.has_value() && state.completedTasks.find(state.taskA.value()) != state.completedTasks.end();

    if (task)
    {
        if (state.stepState == 2)
        {
            if (! state.copyPromptValidated && state.copyKnobIndex == 0u && state.copyKnobRetryCount == 0u)
            {
                const HWND popup = state.fileOps ? state.fileOps->GetPopupHwndForSelfTest() : nullptr;
                if (! popup)
                {
                    return false;
                }

                FileOperationsPopupInternal::PopupSelfTestInvoke invoke{};
                invoke.kind   = FileOperationsPopupInternal::PopupHitTest::Kind::TaskSpeedLimit;
                invoke.taskId = state.taskA.value();
                invoke.data   = 1u;
                if (! InvokePopupSelfTest(popup, invoke))
                {
                    Fail(L"Failed to invoke custom speed-limit prompt via popup self-test message.");
                    return true;
                }

                state.stepState = 3;
                return false;
            }

            if (! task->HasStarted())
            {
                return false;
            }

            state.markerTick = nowTick;
            state.stepState  = 6;
            return false;
        }

        if (state.stepState == 3)
        {
            const HWND prompt = GetFileOperationsSpeedLimitPromptHandle();
            if (! prompt)
            {
                return false;
            }

            FileOperationsSpeedLimitPromptDebugSnapshot snapshot{};
            if (! DebugGetFileOperationsSpeedLimitPromptSnapshot(snapshot))
            {
                Fail(L"Failed to capture custom speed-limit prompt snapshot.");
                return true;
            }

            if (! snapshot.usesDxUiHost)
            {
                Fail(L"Custom speed-limit prompt is not using the shared DxUi host.");
                return true;
            }

            if (snapshot.visibleChildWindowCount > 1u)
            {
                Fail(std::format(
                    L"Custom speed-limit prompt should not expose more than one visible text-input bridge child window, got {} visible child window(s).",
                    snapshot.visibleChildWindowCount));
                return true;
            }

            if (! DebugSetFileOperationsSpeedLimitPromptText(L"invalid-limit"))
            {
                Fail(L"Failed to write invalid text into the custom speed-limit prompt.");
                return true;
            }

            if (! DebugConfirmFileOperationsSpeedLimitPrompt())
            {
                Fail(L"Failed to submit invalid text in the custom speed-limit prompt.");
                return true;
            }

            state.stepState = 4;
            return false;
        }

        if (state.stepState == 4)
        {
            const HWND prompt = GetFileOperationsSpeedLimitPromptHandle();
            if (! prompt)
            {
                Fail(L"Custom speed-limit prompt closed unexpectedly after invalid submission.");
                return true;
            }

            FileOperationsSpeedLimitPromptDebugSnapshot snapshot{};
            if (! DebugGetFileOperationsSpeedLimitPromptSnapshot(snapshot))
            {
                Fail(L"Failed to capture validation snapshot from the custom speed-limit prompt.");
                return true;
            }

            if (snapshot.validationText.empty())
            {
                Fail(L"Custom speed-limit prompt did not surface validation after invalid input.");
                return true;
            }

            if (! DebugSetFileOperationsSpeedLimitPromptText(L"64KB"))
            {
                Fail(L"Failed to write valid text into the custom speed-limit prompt.");
                return true;
            }

            if (! DebugConfirmFileOperationsSpeedLimitPrompt())
            {
                Fail(L"Failed to confirm valid text in the custom speed-limit prompt.");
                return true;
            }

            state.stepState = 5;
            return false;
        }

        if (state.stepState == 5)
        {
            if (GetFileOperationsSpeedLimitPromptHandle() != nullptr)
            {
                return false;
            }

            const uint64_t promptLimit = task->_desiredSpeedLimitBytesPerSecond.load(std::memory_order_acquire);
            if (promptLimit != kPromptSpeedLimit)
            {
                return false;
            }

            const uint64_t speedLimit = state.copyKnobRetryCount == 0   ? (512ull * 1024ull)
                                        : state.copyKnobRetryCount == 1 ? (128ull * 1024ull)
                                                                        : kPromptSpeedLimit;
            task->SetDesiredSpeedLimit(speedLimit);
            state.copyPromptValidated = true;
            state.stepState           = 2;
            return false;
        }

        if (state.stepState == 6)
        {
            size_t inFlightCount     = 0;
            unsigned int activeCalls = 0;
            {
                std::scoped_lock lock(task->_inFlightFilesMutex, task->_perItemInFlightCallsMutex);
                inFlightCount = task->_inFlightFileCount;
                activeCalls   = static_cast<unsigned int>(task->_perItemInFlightCallCount);
            }

            if (conc == 1u)
            {
                if (inFlightCount > 1u)
                {
                    Fail(L"copyMoveMaxConcurrency=1 still produced >1 in-flight entries.");
                    return true;
                }
            }
            else
            {
                if (inFlightCount <= 1u)
                {
                    if (state.markerTick != 0 && nowTick >= state.markerTick && (nowTick - state.markerTick) > 15'000ull)
                    {
                        Fail(L"Expected >1 in-flight entries but did not observe them.");
                        return true;
                    }
                    return false;
                }

                const uint64_t desiredLimit   = task->_desiredSpeedLimitBytesPerSecond.load(std::memory_order_acquire);
                const uint64_t appliedLimit   = task->_appliedSpeedLimitBytesPerSecond.load(std::memory_order_acquire);
                const uint64_t effectiveLimit = task->_effectiveSpeedLimitBytesPerSecond.load(std::memory_order_acquire);
                if (! state.copySpeedLimitCleared && desiredLimit > 0 && activeCalls > 1u)
                {
                    const uint64_t expectedPerCall = std::max<uint64_t>(uint64_t{1}, desiredLimit / static_cast<uint64_t>(activeCalls));
                    if (appliedLimit == expectedPerCall && effectiveLimit == desiredLimit)
                    {
                        state.copyKnobObservedPerCallShare        = true;
                        state.copyKnobObservedActiveCalls         = activeCalls;
                        state.copyKnobObservedDesiredSpeedLimit   = desiredLimit;
                        state.copyKnobObservedAppliedSpeedLimit   = appliedLimit;
                        state.copyKnobObservedEffectiveSpeedLimit = effectiveLimit;
                    }
                }

                if (! state.copyKnobObservedPerCallShare)
                {
                    if (state.markerTick != 0 && nowTick >= state.markerTick && (nowTick - state.markerTick) > 15'000ull)
                    {
                        Fail(L"Expected the task bandwidth limit to be shared by concurrent per-item calls but did not observe it.");
                        return true;
                    }
                    return false;
                }
            }

            // Keep the observation window open until concurrency and per-call sharing are
            // proved. A wall-clock release could drain short items before this UI tick.
            Debug::Perf::Emit(L"FileOps.SelfTest.CopyMoveKnobObserved",
                              std::format(L"configured={};activeCalls={}", conc, activeCalls),
                              (nowTick - state.copyTaskStartTick) * 1000ull,
                              inFlightCount,
                              state.copyKnobObservedPerCallShare ? 1u : 0u,
                              S_OK);
            task->SetDesiredSpeedLimit(0);
            state.copySpeedLimitCleared = true;
            state.stepState             = 7;
            return false;
        }
    }
    else if (! completed)
    {
        return false;
    }
    else if (state.stepState < 7)
    {
        if (conc == 1u)
        {
            state.stepState = 7;
            return false;
        }

        if (state.copyKnobRetryCount < 2)
        {
            if (! RecreateEmptyDirectory(dstDir))
            {
                Fail(L"Failed to reset copy-dst directory for knob retry.");
                return true;
            }

            if (state.taskA.has_value())
            {
                state.completedTasks.erase(state.taskA.value());
            }
            state.taskA.reset();
            state.markerTick                          = 0;
            state.copyTaskStartTick                   = 0;
            state.copySpeedLimitCleared               = false;
            state.copyPromptValidated                 = false;
            state.copyKnobObservedPerCallShare        = false;
            state.copyKnobObservedActiveCalls         = 0;
            state.copyKnobObservedDesiredSpeedLimit   = 0;
            state.copyKnobObservedAppliedSpeedLimit   = 0;
            state.copyKnobObservedEffectiveSpeedLimit = 0;
            ++state.copyKnobRetryCount;
            state.stepState = 1;
            return false;
        }

        Fail(L"Phase7_ParallelCopyMoveKnobs completed before concurrency and per-call sharing could be proved after bounded retries.");
        return true;
    }

    if (! completed)
    {
        return false;
    }

    // Task completion can beat a final directory enumeration refresh on disk by a short window.
    if (! WaitForFileCount(dstDir, expectedCount, 5'000ull))
    {
        const size_t dstCount = CountFiles(dstDir);
        Fail(std::format(L"Copy output mismatch: expected {} files, got {}.", expectedCount, dstCount));
        return true;
    }

    ++state.copyKnobIndex;
    state.copyKnobRetryCount = 0;
    state.stepState          = 1;
    return false;
}
case SelfTestState::Step::Phase7_CopyMoveConcurrency16Perf:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 300'000ull))
    {
        Fail(L"Phase7_CopyMoveConcurrency16Perf timed out.");
        return true;
    }

    constexpr unsigned int kBaselineConcurrency  = 8u;
    constexpr unsigned int kCandidateConcurrency = 16u;
    constexpr int kFileCount                     = 24;
    constexpr size_t kFileBytes                  = 8ull * 1024ull * 1024ull;

    const std::filesystem::path baselineSrcDir  = state.tempRoot / L"copy-concurrency-8-src";
    const std::filesystem::path candidateSrcDir = state.tempRoot / L"copy-concurrency-16-src";
    const std::filesystem::path baselineDstDir  = state.tempRoot / L"copy-concurrency-8-dst";
    const std::filesystem::path candidateDstDir = state.tempRoot / L"copy-concurrency-16-dst";

    const auto seedSourceDir = [&](const std::filesystem::path& root, std::wstring_view label) noexcept -> bool
    {
        if (! RecreateEmptyDirectory(root))
        {
            Fail(std::format(L"Failed to reset {}.", label));
            return false;
        }

        for (int i = 0; i < kFileCount; ++i)
        {
            const std::filesystem::path file = root / std::format(L"payload_{:02}.bin", i);
            if (! WriteTestFile(file, kFileBytes))
            {
                Fail(std::format(L"Failed to write {} file {}.", label, file.native()));
                return false;
            }
        }

        return true;
    };

    const auto applyCopyMoveConfig = [&](unsigned int concurrency, std::wstring_view label) noexcept -> bool
    {
        const std::string config = std::format(
            R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":{},"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"recycleBinBatchSize":500,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve","searchBackendPreference":"auto","searchMaxDirectoryWalkers":4}})json",
            concurrency);
        if (! SetPluginConfiguration(state.infoLocal.get(), config))
        {
            Fail(std::format(L"Failed to apply local plugin config for {}.", label));
            return false;
        }
        return true;
    };

    const auto startCopy = [&](const std::filesystem::path& srcDir,
                               const std::filesystem::path& dstDir,
                               std::optional<std::uint64_t>& taskSlot,
                               std::wstring_view label) noexcept -> bool
    {
        if (! RecreateEmptyDirectory(dstDir))
        {
            Fail(std::format(L"Failed to reset {} destination.", label));
            return false;
        }

        std::vector<std::filesystem::path> sources = CollectFiles(srcDir, 512u);
        if (sources.size() != static_cast<size_t>(kFileCount))
        {
            Fail(std::format(L"{} expected {} source files, got {}.", label, kFileCount, sources.size()));
            return false;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);
        taskSlot                    = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 std::move(sources),
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"Failed to start {}.", label));
            return false;
        }

        return true;
    };

    const auto observeTask = [&](FolderWindow::FileOperationState::Task* task, size_t& maxActive, unsigned int& configured) noexcept
    {
        if (! task)
        {
            return;
        }

        const unsigned int effectiveBudget = task->_effectiveConcurrencyBudget.load(std::memory_order_acquire);
        if (effectiveBudget == 0u)
        {
            return;
        }

        std::scoped_lock lock(task->_perItemInFlightCallsMutex);
        maxActive  = (std::max)(maxActive, task->_perItemInFlightCallCount);
        configured = (std::max)(configured, effectiveBudget);
    };

    const auto finalizeCopy = [&](const std::optional<std::uint64_t>& taskSlot,
                                  const std::filesystem::path& dstDir,
                                  uint64_t& durationOut,
                                  unsigned int expectedConfigured,
                                  unsigned int& observedConfigured,
                                  std::wstring_view label) noexcept -> int
    {
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"{} was never started.", label));
            return -1;
        }

        const auto completionIt = state.completedTasks.find(taskSlot.value());
        if (completionIt == state.completedTasks.end())
        {
            return 0;
        }

        const CompletedTaskInfo& completion = completionIt->second;
        if (FAILED(completion.hr))
        {
            Fail(std::format(L"{} failed: hr=0x{:08X}.", label, static_cast<unsigned long>(completion.hr)));
            return -1;
        }

        if (! completion.started)
        {
            Fail(std::format(L"{} never reported started.", label));
            return -1;
        }

        if (! WaitForFileCount(dstDir, static_cast<size_t>(kFileCount), 15'000ull))
        {
            const size_t dstCount = CountFiles(dstDir);
            Fail(std::format(L"{} output mismatch: expected {} files, got {}.", label, kFileCount, dstCount));
            return -1;
        }

        durationOut = (state.copyMoveConcurrencyPerfRunStartTick != 0 && completion.completionTick >= state.copyMoveConcurrencyPerfRunStartTick)
                          ? static_cast<uint64_t>(completion.completionTick - state.copyMoveConcurrencyPerfRunStartTick) * 1000ull
                          : 0ull;
        if (durationOut == 0)
        {
            Fail(std::format(L"{} captured zero duration.", label));
            return -1;
        }

        if (observedConfigured == 0u && completion.configuredMaxConcurrency != 0u)
        {
            observedConfigured = completion.configuredMaxConcurrency;
        }

        if (observedConfigured != expectedConfigured)
        {
            Fail(std::format(L"{} expected configured concurrency {} but observed {}.", label, expectedConfigured, observedConfigured));
            return -1;
        }

        return 1;
    };

    if (state.stepState == 0)
    {
        BeginSelfTestSharedTransferLimit(state, kCandidateConcurrency);
        state.taskA.reset();
        state.taskB.reset();
        state.copyMoveConcurrencyPerfRunStartTick        = 0;
        state.copyMoveConcurrencyPerfBaselineUs          = 0;
        state.copyMoveConcurrencyPerfCandidateUs         = 0;
        state.copyMoveConcurrencyPerfBaselineConfigured  = 0;
        state.copyMoveConcurrencyPerfCandidateConfigured = 0;
        state.copyMoveConcurrencyPerfBaselineMaxActive   = 0;
        state.copyMoveConcurrencyPerfCandidateMaxActive  = 0;

        if (! seedSourceDir(baselineSrcDir, L"copy-concurrency-8 source") || ! seedSourceDir(candidateSrcDir, L"copy-concurrency-16 source"))
        {
            return true;
        }

        if (! applyCopyMoveConfig(kBaselineConcurrency, L"copy-concurrency baseline") ||
            ! startCopy(baselineSrcDir, baselineDstDir, state.taskA, L"copy-concurrency baseline"))
        {
            return true;
        }

        state.copyMoveConcurrencyPerfRunStartTick = nowTick;
        state.stepState                           = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        observeTask(state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr,
                    state.copyMoveConcurrencyPerfBaselineMaxActive,
                    state.copyMoveConcurrencyPerfBaselineConfigured);

        const int baselineStatus = finalizeCopy(state.taskA,
                                                baselineDstDir,
                                                state.copyMoveConcurrencyPerfBaselineUs,
                                                kBaselineConcurrency,
                                                state.copyMoveConcurrencyPerfBaselineConfigured,
                                                L"copy-concurrency baseline");
        if (baselineStatus < 0)
        {
            return true;
        }
        if (baselineStatus == 0)
        {
            return false;
        }

        if (! applyCopyMoveConfig(kCandidateConcurrency, L"copy-concurrency candidate") ||
            ! startCopy(candidateSrcDir, candidateDstDir, state.taskB, L"copy-concurrency candidate"))
        {
            return true;
        }

        state.copyMoveConcurrencyPerfRunStartTick = nowTick;
        state.stepState                           = 2;
        return false;
    }

    observeTask(state.taskB.has_value() ? state.fileOps->FindTask(state.taskB.value()) : nullptr,
                state.copyMoveConcurrencyPerfCandidateMaxActive,
                state.copyMoveConcurrencyPerfCandidateConfigured);

    const int candidateStatus = finalizeCopy(state.taskB,
                                             candidateDstDir,
                                             state.copyMoveConcurrencyPerfCandidateUs,
                                             kCandidateConcurrency,
                                             state.copyMoveConcurrencyPerfCandidateConfigured,
                                             L"copy-concurrency candidate");
    if (candidateStatus < 0)
    {
        return true;
    }
    if (candidateStatus == 0)
    {
        return false;
    }

    const std::wstring detail =
        std::format(L"fileCount={} fileBytes={} baselineConcurrency={} candidateConcurrency={} baselineMaxActive={} candidateMaxActive={}",
                    kFileCount,
                    kFileBytes,
                    kBaselineConcurrency,
                    kCandidateConcurrency,
                    state.copyMoveConcurrencyPerfBaselineMaxActive,
                    state.copyMoveConcurrencyPerfCandidateMaxActive);
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyMoveConcurrency8",
                      detail,
                      state.copyMoveConcurrencyPerfBaselineUs,
                      state.copyMoveConcurrencyPerfBaselineMaxActive,
                      kBaselineConcurrency,
                      S_OK);
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyMoveConcurrency16",
                      detail,
                      state.copyMoveConcurrencyPerfCandidateUs,
                      state.copyMoveConcurrencyPerfCandidateMaxActive,
                      kCandidateConcurrency,
                      S_OK);
    const uint64_t improvementUs = (state.copyMoveConcurrencyPerfBaselineUs > state.copyMoveConcurrencyPerfCandidateUs)
                                       ? (state.copyMoveConcurrencyPerfBaselineUs - state.copyMoveConcurrencyPerfCandidateUs)
                                       : 0ull;
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyMoveConcurrencyImprovement",
                      detail,
                      improvementUs,
                      state.copyMoveConcurrencyPerfBaselineUs,
                      state.copyMoveConcurrencyPerfCandidateUs,
                      S_OK);

    AppendLog(std::format(L"Phase7_CopyMoveConcurrency16Perf baseline={}us candidate={}us active8={} active16={}",
                          state.copyMoveConcurrencyPerfBaselineUs,
                          state.copyMoveConcurrencyPerfCandidateUs,
                          state.copyMoveConcurrencyPerfBaselineMaxActive,
                          state.copyMoveConcurrencyPerfCandidateMaxActive));

    RestoreSelfTestSharedTransferLimit(state);
    NextStep(state, SelfTestState::Step::Phase7_AutoConcurrencyHints);
    return false;
}
case SelfTestState::Step::Phase7_AutoConcurrencyHints:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 300'000ull))
    {
        const bool manualCompleted = state.taskA.has_value() && state.completedTasks.find(state.taskA.value()) != state.completedTasks.end();
        const bool autoCompleted   = state.taskB.has_value() && state.completedTasks.find(state.taskB.value()) != state.completedTasks.end();
        const bool deleteCompleted = state.taskC.has_value() && state.completedTasks.find(state.taskC.value()) != state.completedTasks.end();
        Fail(std::format(L"Phase7_AutoConcurrencyHints timed out. stepState={} manualCompleted={} autoCompleted={} deleteCompleted={} "
                         L"popupAutoObserved={} completedPopupAutoObserved={} popupDeleteObserved={} completedPopupDeleteObserved={} "
                         L"manualConfigured={} autoConfigured={} deleteConfigured={}.",
                         state.stepState,
                         manualCompleted,
                         autoCompleted,
                         deleteCompleted,
                         state.autoConcurrencyAutoPopupObserved,
                         state.autoConcurrencyAutoCompletedPopupObserved,
                         state.autoDeletePopupObserved,
                         state.autoDeleteCompletedPopupObserved,
                         state.autoConcurrencyManualConfigured,
                         state.autoConcurrencyAutoConfigured,
                         state.autoDeleteConfigured));
        return true;
    }

    constexpr unsigned int kManualCopyConcurrency = 1u;
    // Auto mode resolves to the storage profile's preferred concurrency (the engine probes the
    // real medium since Fairstream 5D), so the expectation must come from the same probe
    // instead of a flat constant.
    unsigned int kAutoCopyConcurrency   = 4u;
    unsigned int kAutoDeleteConcurrency = 8u;
    {
        FileSystemStorageCharacteristics storageCharacteristics{};
        storageCharacteristics.sizeBytes    = sizeof(storageCharacteristics);
        const std::wstring storageProbePath = state.tempRoot.wstring();
        if (state.fsLocal && SUCCEEDED(state.fsLocal->GetStorageCharacteristics(storageProbePath.c_str(), &storageCharacteristics)))
        {
            if (storageCharacteristics.preferredCopyMoveConcurrency != 0u)
            {
                kAutoCopyConcurrency = storageCharacteristics.preferredCopyMoveConcurrency;
            }
            if (storageCharacteristics.preferredDeleteConcurrency != 0u)
            {
                kAutoDeleteConcurrency = storageCharacteristics.preferredDeleteConcurrency;
            }
        }
    }
    constexpr int kCopyFileCount      = 16;
    constexpr size_t kCopyFileBytes   = 4ull * 1024ull * 1024ull;
    constexpr int kDeleteFileCount    = 256;
    constexpr size_t kDeleteFileBytes = 256ull * 1024ull;

    const std::filesystem::path manualSrcDir  = state.tempRoot / L"auto-concurrency-manual-src";
    const std::filesystem::path manualDstDir  = state.tempRoot / L"auto-concurrency-manual-dst";
    const std::filesystem::path autoSrcDir    = state.tempRoot / L"auto-concurrency-auto-src";
    const std::filesystem::path autoDstDir    = state.tempRoot / L"auto-concurrency-auto-dst";
    const std::filesystem::path autoDeleteDir = state.tempRoot / L"auto-concurrency-delete";

    const auto waitForLocalConfig = [&](std::string_view expectedMode,
                                        unsigned int expectedCopyConcurrency,
                                        unsigned int expectedDeleteConcurrency,
                                        std::wstring_view label) noexcept -> bool
    {
        if (! state.fsLocal && ! state.infoLocal)
        {
            Fail(std::format(L"{} could not resolve local plugin configuration interface.", label));
            return false;
        }

        wil::com_ptr<IInformations> liveInfo;
        if (state.fsLocal)
        {
            static_cast<void>(state.fsLocal->QueryInterface(__uuidof(IInformations), liveInfo.put_void()));
        }

        IInformations* const info = liveInfo ? liveInfo.get() : state.infoLocal.get();
        if (! info)
        {
            Fail(std::format(L"{} could not query local plugin configuration.", label));
            return false;
        }

        const std::string modeNeedle   = std::format("\"concurrencyMode\":\"{}\"", expectedMode);
        const std::string copyNeedle   = std::format("\"copyMoveMaxConcurrency\":{}", expectedCopyConcurrency);
        const std::string deleteNeedle = std::format("\"deleteMaxConcurrency\":{}", expectedDeleteConcurrency);
        std::string lastConfig;
        const ULONGLONG startTick = GetTickCount64();
        for (;;)
        {
            const char* configUtf8 = nullptr;
            if (SUCCEEDED(info->GetConfiguration(&configUtf8)) && configUtf8)
            {
                lastConfig.assign(configUtf8);
                if (lastConfig.find(modeNeedle) != std::string::npos && lastConfig.find(copyNeedle) != std::string::npos &&
                    lastConfig.find(deleteNeedle) != std::string::npos)
                {
                    return true;
                }
            }

            const ULONGLONG nowTick = GetTickCount64();
            if ((nowTick - startTick) >= 2000ull)
            {
                Fail(std::format(L"{} live local plugin config did not converge within timeout. expectedMode='{}' copy={} delete={} config='{}'.",
                                 label,
                                 std::wstring(expectedMode.begin(), expectedMode.end()),
                                 expectedCopyConcurrency,
                                 expectedDeleteConcurrency,
                                 std::wstring(lastConfig.begin(), lastConfig.end())));
                return false;
            }

            ::Sleep(10);
        }
    };

    const auto seedSourceDir = [&](const std::filesystem::path& root, std::wstring_view label) noexcept -> bool
    {
        if (! RecreateEmptyDirectory(root))
        {
            Fail(std::format(L"Failed to reset {}.", label));
            return false;
        }

        for (int i = 0; i < kCopyFileCount; ++i)
        {
            const std::filesystem::path file = root / std::format(L"payload_{:02}.bin", i);
            if (! WriteTestFile(file, kCopyFileBytes))
            {
                Fail(std::format(L"Failed to write {} file {}.", label, file.native()));
                return false;
            }
        }

        return true;
    };

    const auto applyLocalConfig =
        [&](std::string_view mode, unsigned int copyConcurrency, unsigned int deleteConcurrency, std::wstring_view label) noexcept -> bool
    {
        const std::string config = std::format(
            R"json({{"concurrencyMode":"{}","copyMoveMaxConcurrency":{},"deleteMaxConcurrency":{},"deleteRecycleBinMaxConcurrency":1,"recycleBinBatchSize":500,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve","searchBackendPreference":"auto","searchMaxDirectoryWalkers":4}})json",
            mode,
            copyConcurrency,
            deleteConcurrency);
        if (! SetPluginConfiguration(state.infoLocal.get(), config))
        {
            Fail(std::format(L"Failed to apply local plugin config for {}.", label));
            return false;
        }

        state.localConfigDirty = true;
        return waitForLocalConfig(mode, copyConcurrency, deleteConcurrency, label);
    };

    const auto startCopy = [&](const std::filesystem::path& srcDir,
                               const std::filesystem::path& dstDir,
                               std::optional<std::uint64_t>& taskSlot,
                               std::wstring_view label) noexcept -> bool
    {
        if (! RecreateEmptyDirectory(dstDir))
        {
            Fail(std::format(L"Failed to reset {} destination.", label));
            return false;
        }

        std::vector<std::filesystem::path> sources = CollectFiles(srcDir, 512u);
        if (sources.size() != static_cast<size_t>(kCopyFileCount))
        {
            Fail(std::format(L"{} expected {} source files, got {}.", label, kCopyFileCount, sources.size()));
            return false;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);
        taskSlot                    = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 std::move(sources),
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"Failed to start {}.", label));
            return false;
        }

        return true;
    };

    const auto observeConfigured = [&](FolderWindow::FileOperationState::Task* task, unsigned int& configured) noexcept
    {
        if (! task)
        {
            return;
        }

        const unsigned int effectiveBudget = task->_effectiveConcurrencyBudget.load(std::memory_order_acquire);
        if (effectiveBudget == 0u)
        {
            return;
        }

        configured = (std::max)(configured, effectiveBudget);
    };

    const auto finalizeCopy = [&](const std::optional<std::uint64_t>& taskSlot,
                                  const std::filesystem::path& dstDir,
                                  uint64_t& durationOut,
                                  unsigned int expectedConfigured,
                                  unsigned int& observedConfigured,
                                  std::wstring_view label) noexcept -> int
    {
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"{} was never started.", label));
            return -1;
        }

        const auto completionIt = state.completedTasks.find(taskSlot.value());
        if (completionIt == state.completedTasks.end())
        {
            return 0;
        }

        const CompletedTaskInfo& completion = completionIt->second;
        if (FAILED(completion.hr))
        {
            Fail(std::format(L"{} failed: hr=0x{:08X}.", label, static_cast<unsigned long>(completion.hr)));
            return -1;
        }

        if (! completion.started)
        {
            Fail(std::format(L"{} never reported started.", label));
            return -1;
        }

        if (! WaitForFileCount(dstDir, static_cast<size_t>(kCopyFileCount), 15'000ull))
        {
            const size_t dstCount = CountFiles(dstDir);
            Fail(std::format(L"{} output mismatch: expected {} files, got {}.", label, kCopyFileCount, dstCount));
            return -1;
        }

        durationOut = (state.autoConcurrencyRunStartTick != 0 && completion.completionTick >= state.autoConcurrencyRunStartTick)
                          ? static_cast<uint64_t>(completion.completionTick - state.autoConcurrencyRunStartTick) * 1000ull
                          : 0ull;
        if (durationOut == 0)
        {
            Fail(std::format(L"{} captured zero duration.", label));
            return -1;
        }

        if (observedConfigured == 0u && completion.configuredMaxConcurrency != 0u)
        {
            observedConfigured = completion.configuredMaxConcurrency;
        }

        if (observedConfigured != expectedConfigured)
        {
            Fail(std::format(L"{} expected configured concurrency {} but observed {}.", label, expectedConfigured, observedConfigured));
            return -1;
        }

        return 1;
    };

    const auto startDelete = [&](std::optional<std::uint64_t>& taskSlot, std::wstring_view label) noexcept -> bool
    {
        std::vector<std::filesystem::path> deletePaths;
        if (! CreateSiblingFiles(autoDeleteDir, kDeleteFileCount, kDeleteFileBytes, deletePaths))
        {
            Fail(std::format(L"Failed to create sibling files for {}.", label));
            return false;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_CONTINUE_ON_ERROR | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);
        taskSlot                    = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_DELETE,
                                                                 FolderWindow::Pane::Left,
                                                                 std::nullopt,
                                                                 state.fsLocal,
                                                                 std::move(deletePaths),
                                                                 {},
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"Failed to start {}.", label));
            return false;
        }

        return true;
    };

    const auto finalizeDelete = [&](const std::optional<std::uint64_t>& taskSlot,
                                    unsigned int expectedConfigured,
                                    unsigned int& observedConfigured,
                                    std::wstring_view label) noexcept -> int
    {
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"{} was never started.", label));
            return -1;
        }

        const auto completionIt = state.completedTasks.find(taskSlot.value());
        if (completionIt == state.completedTasks.end())
        {
            return 0;
        }

        const CompletedTaskInfo& completion = completionIt->second;
        if (FAILED(completion.hr))
        {
            Fail(std::format(L"{} failed: hr=0x{:08X}.", label, static_cast<unsigned long>(completion.hr)));
            return -1;
        }

        if (! completion.started)
        {
            Fail(std::format(L"{} never reported started.", label));
            return -1;
        }

        if (observedConfigured == 0u && completion.configuredMaxConcurrency != 0u)
        {
            observedConfigured = completion.configuredMaxConcurrency;
        }

        if (observedConfigured != expectedConfigured)
        {
            Fail(std::format(L"{} expected configured concurrency {} but observed {}.", label, expectedConfigured, observedConfigured));
            return -1;
        }

        const std::vector<std::filesystem::path> remaining = CollectFiles(autoDeleteDir, 128u);
        if (! remaining.empty())
        {
            Fail(std::format(L"{} left {} undeleted files.", label, remaining.size()));
            return -1;
        }

        return 1;
    };

    const auto verifyAutoConcurrencyDiagnostics = [&](uint64_t taskId,
                                                      std::wstring_view expectedOperation,
                                                      unsigned int expectedAutoConcurrency,
                                                      unsigned int expectedEffectiveConcurrency,
                                                      std::wstring_view label) noexcept -> int
    {
        const std::filesystem::path settingsPath = Common::Settings::GetSettingsPath(L"RedSalamander");
        if (settingsPath.empty())
        {
            Fail(std::format(L"{} could not resolve settings path for diagnostics lookup.", label));
            return -1;
        }

        const std::filesystem::path settingsDir = settingsPath.parent_path();
        const std::filesystem::path logsDir     = settingsDir.parent_path().empty() ? (settingsDir / L"Logs") : (settingsDir.parent_path() / L"Logs");

        std::filesystem::path diagnosticsPath;
        std::error_code ec;
        for (std::filesystem::directory_iterator it(logsDir, ec), end; ! ec && it != end; it.increment(ec))
        {
            const auto& de = *it;
            if (! de.is_regular_file(ec))
            {
                continue;
            }

            const std::wstring fileName = de.path().filename().wstring();
            if (fileName.rfind(L"FileOperations-", 0) != 0 || de.path().extension().wstring() != L".jsonl")
            {
                continue;
            }

            if (diagnosticsPath.empty() || de.path().filename().wstring() > diagnosticsPath.filename().wstring())
            {
                diagnosticsPath = de.path();
            }
        }

        if (diagnosticsPath.empty())
        {
            return 0;
        }

        std::wstring diagnosticsText;
        if (! ReadUtf16TextFile(diagnosticsPath, diagnosticsText))
        {
            return 0;
        }

        std::wstring line;
        const std::wstring operationNeedle = std::format(L"\"op\":\"{}\"", expectedOperation);
        if (! TryFindDiagnosticLine(diagnosticsText, taskId, L"task.autoConcurrency", line, operationNeedle))
        {
            return 0;
        }

        const std::wstring autoNeedle      = std::format(L"\"autoTunedConcurrency\":{}", expectedAutoConcurrency);
        const std::wstring effectiveNeedle = std::format(L"\"effectiveConcurrencyBudget\":{}", expectedEffectiveConcurrency);
        if (line.find(L"\"concurrencyMode\":\"auto\"") == std::wstring::npos || line.find(L"\"storageType\":\"") == std::wstring::npos ||
            line.find(autoNeedle) == std::wstring::npos || line.find(effectiveNeedle) == std::wstring::npos)
        {
            Fail(std::format(L"{} diagnostics line missing expected auto-concurrency fields: {}.", label, line));
            return -1;
        }

        return 1;
    };

    const auto verifyAutoConcurrencyPopup = [&](const std::optional<std::uint64_t>& taskSlot,
                                                unsigned int expectedAutoConcurrency,
                                                unsigned int expectedEffectiveConcurrency,
                                                bool& observed,
                                                unsigned int& resolvedOut,
                                                unsigned int& appliedOut,
                                                std::wstring_view label) noexcept -> int
    {
        if (observed)
        {
            return 1;
        }
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"{} was never started for popup diagnostics.", label));
            return -1;
        }

        FileOperationsPopupInternal::TaskSnapshot popupSnapshot{};
        if (! TryGetPopupTaskSnapshot(state.fileOps, taskSlot.value(), popupSnapshot))
        {
            return 0;
        }

        if (! popupSnapshot.autoConcurrencyUsed || popupSnapshot.autoTunedConcurrency != expectedAutoConcurrency ||
            popupSnapshot.effectiveConcurrencyBudget != expectedEffectiveConcurrency)
        {
            if (! popupSnapshot.finished &&
                (! popupSnapshot.autoConcurrencyUsed || popupSnapshot.autoTunedConcurrency == 0u || popupSnapshot.effectiveConcurrencyBudget == 0u))
            {
                return 0;
            }

            const auto* liveTask                = state.fileOps ? state.fileOps->FindTask(taskSlot.value()) : nullptr;
            const bool liveAutoUsed             = liveTask ? liveTask->_autoConcurrencyUsed.load(std::memory_order_acquire) : false;
            const unsigned int liveResolved     = liveTask ? liveTask->_autoTunedConcurrency.load(std::memory_order_acquire) : 0u;
            const unsigned int liveApplied      = liveTask ? liveTask->_effectiveConcurrencyBudget.load(std::memory_order_acquire) : 0u;
            const unsigned int liveConfigured   = liveTask ? liveTask->_effectiveConcurrencyBudget.load(std::memory_order_acquire) : 0u;
            const unsigned int liveFlags        = liveTask ? static_cast<unsigned int>(liveTask->_flags) : 0u;
            HRESULT storageHr                   = E_FAIL;
            unsigned int storagePreferredCopy   = 0u;
            unsigned int storagePreferredDelete = 0u;
            if (liveTask && state.fsLocal && ! liveTask->_sourcePaths.empty())
            {
                FileSystemStorageCharacteristics characteristics{};
                characteristics.sizeBytes = sizeof(FileSystemStorageCharacteristics);
                storageHr                 = state.fsLocal->GetStorageCharacteristics(liveTask->_sourcePaths.front().c_str(), &characteristics);
                if (SUCCEEDED(storageHr))
                {
                    storagePreferredCopy   = characteristics.preferredCopyMoveConcurrency;
                    storagePreferredDelete = characteristics.preferredDeleteConcurrency;
                }
            }
            if (liveTask && liveApplied == 0u)
            {
                return 0;
            }
            Fail(std::format(L"{} popup diagnostics mismatch: popupFinished={} autoUsed={} resolved={} applied={} livePresent={} liveAutoUsed={} "
                             L"liveResolved={} liveApplied={} liveConfigured={} liveFlags=0x{:08X} storageHr=0x{:08X} storageCopy={} storageDelete={}.",
                             label,
                             popupSnapshot.finished,
                             popupSnapshot.autoConcurrencyUsed,
                             popupSnapshot.autoTunedConcurrency,
                             popupSnapshot.effectiveConcurrencyBudget,
                             liveTask != nullptr,
                             liveAutoUsed,
                             liveResolved,
                             liveApplied,
                             liveConfigured,
                             liveFlags,
                             static_cast<unsigned long>(storageHr),
                             storagePreferredCopy,
                             storagePreferredDelete));
            return -1;
        }

        observed    = true;
        resolvedOut = popupSnapshot.autoTunedConcurrency;
        appliedOut  = popupSnapshot.effectiveConcurrencyBudget;
        return 1;
    };

    const auto verifyCompletedAutoConcurrencyPopup = [&](const std::optional<std::uint64_t>& taskSlot,
                                                         unsigned int expectedAutoConcurrency,
                                                         unsigned int expectedEffectiveConcurrency,
                                                         bool& observed,
                                                         unsigned int& resolvedOut,
                                                         unsigned int& appliedOut,
                                                         std::wstring_view label) noexcept -> int
    {
        if (observed)
        {
            return 1;
        }
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"{} was never started for completed popup diagnostics.", label));
            return -1;
        }

        if (state.completedTasks.find(taskSlot.value()) == state.completedTasks.end())
        {
            return 0;
        }

        FolderWindow::FileOperationState::CompletedTaskSummary completedSummary{};
        bool haveCompletedSummary = false;
        if (state.fileOps)
        {
            std::vector<FolderWindow::FileOperationState::CompletedTaskSummary> summaries;
            state.fileOps->CollectCompletedTasks(summaries);
            for (const auto& candidate : summaries)
            {
                if (candidate.taskId != taskSlot.value())
                {
                    continue;
                }

                completedSummary     = candidate;
                haveCompletedSummary = true;
                break;
            }
        }

        FileOperationsPopupInternal::TaskSnapshot popupSnapshot{};
        const bool havePopupSnapshot = TryGetPopupTaskSnapshot(state.fileOps, taskSlot.value(), popupSnapshot);
        if (havePopupSnapshot && ! popupSnapshot.finished)
        {
            return 0;
        }

        if (havePopupSnapshot)
        {
            if (! popupSnapshot.autoConcurrencyUsed || popupSnapshot.autoTunedConcurrency != expectedAutoConcurrency ||
                popupSnapshot.effectiveConcurrencyBudget != expectedEffectiveConcurrency)
            {
                Fail(std::format(L"{} completed popup diagnostics mismatch: autoUsed={} resolved={} applied={} finished={}.",
                                 label,
                                 popupSnapshot.autoConcurrencyUsed,
                                 popupSnapshot.autoTunedConcurrency,
                                 popupSnapshot.effectiveConcurrencyBudget,
                                 popupSnapshot.finished));
                return -1;
            }

            observed    = true;
            resolvedOut = popupSnapshot.autoTunedConcurrency;
            appliedOut  = popupSnapshot.effectiveConcurrencyBudget;
            return 1;
        }

        if (! haveCompletedSummary)
        {
            return 0;
        }

        if (! completedSummary.autoConcurrencyUsed || completedSummary.autoTunedConcurrency != expectedAutoConcurrency ||
            completedSummary.effectiveConcurrencyBudget != expectedEffectiveConcurrency)
        {
            Fail(std::format(L"{} completed task summary mismatch: autoUsed={} resolved={} applied={}.",
                             label,
                             completedSummary.autoConcurrencyUsed,
                             completedSummary.autoTunedConcurrency,
                             completedSummary.effectiveConcurrencyBudget));
            return -1;
        }

        observed    = true;
        resolvedOut = completedSummary.autoTunedConcurrency;
        appliedOut  = completedSummary.effectiveConcurrencyBudget;
        return 1;
    };

    if (state.stepState == 0)
    {
        BeginSelfTestSharedTransferLimit(state, 16u);
        // Release intentionally disables informational File Operations diagnostics by default.
        // This case asserts the emitted auto-concurrency record, so enable that level for the
        // case; the family cleanup restores the settings snapshot captured during setup.
        EnsureFileOperationsSettingsForSelfTest().diagnosticsInfoEnabled = true;

        state.taskA.reset();
        state.taskB.reset();
        state.taskC.reset();
        state.fileOps->SetAutoDismissSuccess(false);
        state.autoConcurrencyRunStartTick               = 0;
        state.autoConcurrencyManualUs                   = 0;
        state.autoConcurrencyAutoUs                     = 0;
        state.autoConcurrencyManualConfigured           = 0;
        state.autoConcurrencyAutoConfigured             = 0;
        state.autoDeleteConfigured                      = 0;
        state.autoConcurrencyAutoPopupObserved          = false;
        state.autoConcurrencyAutoPopupResolved          = 0;
        state.autoConcurrencyAutoPopupApplied           = 0;
        state.autoConcurrencyAutoCompletedPopupObserved = false;
        state.autoConcurrencyAutoCompletedPopupResolved = 0;
        state.autoConcurrencyAutoCompletedPopupApplied  = 0;
        state.autoDeletePopupObserved                   = false;
        state.autoDeletePopupResolved                   = 0;
        state.autoDeletePopupApplied                    = 0;
        state.autoDeleteCompletedPopupObserved          = false;
        state.autoDeleteCompletedPopupResolved          = 0;
        state.autoDeleteCompletedPopupApplied           = 0;

        if (! seedSourceDir(manualSrcDir, L"auto-concurrency manual source") || ! seedSourceDir(autoSrcDir, L"auto-concurrency auto source"))
        {
            return true;
        }

        if (! applyLocalConfig("manual", kManualCopyConcurrency, 1u, L"auto-concurrency manual copy") ||
            ! startCopy(manualSrcDir, manualDstDir, state.taskA, L"auto-concurrency manual copy"))
        {
            return true;
        }

        state.autoConcurrencyRunStartTick = nowTick;
        state.stepState                   = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        observeConfigured(state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr, state.autoConcurrencyManualConfigured);

        const int manualStatus = finalizeCopy(state.taskA,
                                              manualDstDir,
                                              state.autoConcurrencyManualUs,
                                              kManualCopyConcurrency,
                                              state.autoConcurrencyManualConfigured,
                                              L"auto-concurrency manual copy");
        if (manualStatus < 0)
        {
            return true;
        }
        if (manualStatus == 0)
        {
            return false;
        }

        if (! applyLocalConfig("auto", 1u, 1u, L"auto-concurrency auto copy") ||
            ! startCopy(autoSrcDir, autoDstDir, state.taskB, L"auto-concurrency auto copy"))
        {
            return true;
        }

        state.autoConcurrencyRunStartTick = nowTick;
        state.stepState                   = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        observeConfigured(state.taskB.has_value() ? state.fileOps->FindTask(state.taskB.value()) : nullptr, state.autoConcurrencyAutoConfigured);
        const int autoPopupStatus = verifyAutoConcurrencyPopup(state.taskB,
                                                               kAutoCopyConcurrency,
                                                               kAutoCopyConcurrency,
                                                               state.autoConcurrencyAutoPopupObserved,
                                                               state.autoConcurrencyAutoPopupResolved,
                                                               state.autoConcurrencyAutoPopupApplied,
                                                               L"auto-concurrency auto copy");
        if (autoPopupStatus < 0)
        {
            return true;
        }

        const int autoStatus = finalizeCopy(
            state.taskB, autoDstDir, state.autoConcurrencyAutoUs, kAutoCopyConcurrency, state.autoConcurrencyAutoConfigured, L"auto-concurrency auto copy");
        if (autoStatus < 0)
        {
            return true;
        }
        if (autoStatus == 0)
        {
            return false;
        }

        const int autoCompletedPopupStatus = verifyCompletedAutoConcurrencyPopup(state.taskB,
                                                                                 kAutoCopyConcurrency,
                                                                                 kAutoCopyConcurrency,
                                                                                 state.autoConcurrencyAutoCompletedPopupObserved,
                                                                                 state.autoConcurrencyAutoCompletedPopupResolved,
                                                                                 state.autoConcurrencyAutoCompletedPopupApplied,
                                                                                 L"auto-concurrency auto copy");
        if (autoCompletedPopupStatus < 0)
        {
            return true;
        }
        if (autoCompletedPopupStatus == 0)
        {
            return false;
        }

        if (! applyLocalConfig("auto", 1u, 1u, L"auto-concurrency auto delete") || ! startDelete(state.taskC, L"auto-concurrency auto delete"))
        {
            return true;
        }

        state.stepState = 3;
        return false;
    }

    observeConfigured(state.taskC.has_value() ? state.fileOps->FindTask(state.taskC.value()) : nullptr, state.autoDeleteConfigured);
    const int deletePopupStatus = verifyAutoConcurrencyPopup(state.taskC,
                                                             kAutoDeleteConcurrency,
                                                             kAutoDeleteConcurrency,
                                                             state.autoDeletePopupObserved,
                                                             state.autoDeletePopupResolved,
                                                             state.autoDeletePopupApplied,
                                                             L"auto-concurrency auto delete");
    if (deletePopupStatus < 0)
    {
        return true;
    }

    const int deleteStatus = finalizeDelete(state.taskC, kAutoDeleteConcurrency, state.autoDeleteConfigured, L"auto-concurrency auto delete");
    if (deleteStatus < 0)
    {
        return true;
    }
    if (deleteStatus == 0)
    {
        return false;
    }

    const int deleteCompletedPopupStatus = verifyCompletedAutoConcurrencyPopup(state.taskC,
                                                                               kAutoDeleteConcurrency,
                                                                               kAutoDeleteConcurrency,
                                                                               state.autoDeleteCompletedPopupObserved,
                                                                               state.autoDeleteCompletedPopupResolved,
                                                                               state.autoDeleteCompletedPopupApplied,
                                                                               L"auto-concurrency auto delete");
    if (deleteCompletedPopupStatus < 0)
    {
        return true;
    }
    if (deleteCompletedPopupStatus == 0)
    {
        return false;
    }

    const int autoCopyDiagnostics =
        verifyAutoConcurrencyDiagnostics(state.taskB.value(), L"copy", kAutoCopyConcurrency, kAutoCopyConcurrency, L"auto-concurrency auto copy");
    if (autoCopyDiagnostics < 0)
    {
        return true;
    }
    if (autoCopyDiagnostics == 0)
    {
        return false;
    }

    const int autoDeleteDiagnostics =
        verifyAutoConcurrencyDiagnostics(state.taskC.value(), L"delete", kAutoDeleteConcurrency, kAutoDeleteConcurrency, L"auto-concurrency auto delete");
    if (autoDeleteDiagnostics < 0)
    {
        return true;
    }
    if (autoDeleteDiagnostics == 0)
    {
        return false;
    }

    const std::wstring detail =
        std::format(L"fileCount={} fileBytes={} manualConfigured={} autoConfigured={} deleteConfigured={} popupAuto={}/{} popupDelete={}/{} "
                    L"completedPopupAuto={}/{} completedPopupDelete={}/{}",
                    kCopyFileCount,
                    kCopyFileBytes,
                    state.autoConcurrencyManualConfigured,
                    state.autoConcurrencyAutoConfigured,
                    state.autoDeleteConfigured,
                    state.autoConcurrencyAutoPopupResolved,
                    state.autoConcurrencyAutoPopupApplied,
                    state.autoDeletePopupResolved,
                    state.autoDeletePopupApplied,
                    state.autoConcurrencyAutoCompletedPopupResolved,
                    state.autoConcurrencyAutoCompletedPopupApplied,
                    state.autoDeleteCompletedPopupResolved,
                    state.autoDeleteCompletedPopupApplied);
    Debug::Perf::Emit(
        L"FileOps.SelfTest.AutoConcurrencyManual", detail, state.autoConcurrencyManualUs, state.autoConcurrencyManualConfigured, kManualCopyConcurrency, S_OK);
    Debug::Perf::Emit(
        L"FileOps.SelfTest.AutoConcurrencyAuto", detail, state.autoConcurrencyAutoUs, state.autoConcurrencyAutoConfigured, kAutoCopyConcurrency, S_OK);
    const uint64_t improvementUs =
        (state.autoConcurrencyManualUs > state.autoConcurrencyAutoUs) ? (state.autoConcurrencyManualUs - state.autoConcurrencyAutoUs) : 0ull;
    Debug::Perf::Emit(L"FileOps.SelfTest.AutoConcurrencyImprovement", detail, improvementUs, state.autoConcurrencyManualUs, state.autoConcurrencyAutoUs, S_OK);
    Debug::Perf::Emit(L"FileOps.SelfTest.AutoDeleteConfigured", detail, state.autoDeleteConfigured, kAutoDeleteConcurrency, state.autoDeleteConfigured, S_OK);

    AppendLog(std::format(L"Phase7_AutoConcurrencyHints manual={}us auto={}us configuredManual={} configuredAuto={} configuredDelete={}",
                          state.autoConcurrencyManualUs,
                          state.autoConcurrencyAutoUs,
                          state.autoConcurrencyManualConfigured,
                          state.autoConcurrencyAutoConfigured,
                          state.autoDeleteConfigured));

    RestoreSelfTestSharedTransferLimit(state);
    NextStep(state, SelfTestState::Step::Phase7_PerItemDirectoryCopyInFlightLines);
    return false;
}
case SelfTestState::Step::Phase7_PerItemDirectoryCopyInFlightLines:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 240'000ull))
    {
        Fail(L"Phase7_PerItemDirectoryCopyInFlightLines timed out.");
        return true;
    }

    const std::filesystem::path srcRoot = state.tempRoot / L"peritem-dir-src";
    const std::filesystem::path dstRoot = state.tempRoot / L"peritem-dir-dst";
    const std::filesystem::path srcDir  = srcRoot / L"payload";

    constexpr int kFileCount       = 4;
    constexpr size_t kFileBytes    = 4ull * 1024ull * 1024ull;
    constexpr uint64_t kSpeedLimit = 2ull * 1024ull * 1024ull;

    if (state.stepState == 0)
    {
        static_cast<void>(SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048})json"));

        state.taskA.reset();
        state.markerTick                          = 0;
        state.copyKnobObservedPerCallShare        = false;
        state.copyKnobObservedActiveCalls         = 0;
        state.copyKnobObservedDesiredSpeedLimit   = 0;
        state.copyKnobObservedAppliedSpeedLimit   = 0;
        state.copyKnobObservedEffectiveSpeedLimit = 0;
        state.copyTaskStartTick                   = nowTick;

        if (! RecreateEmptyDirectory(srcRoot) || ! RecreateEmptyDirectory(dstRoot) || ! RecreateEmptyDirectory(srcDir))
        {
            Fail(L"Failed to reset per-item directory copy directories.");
            return true;
        }

        for (int i = 0; i < kFileCount; ++i)
        {
            const std::filesystem::path file = srcDir / std::format(L"p_{:02}.bin", i);
            if (! WriteTestFile(file, kFileBytes))
            {
                Fail(L"Failed to write per-item directory copy test file.");
                return true;
            }
        }

        const FileSystemFlags flags =
            static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);

        state.taskA = StartFileOperationAndGetId(state.fileOps,
                                                 FILESYSTEM_COPY,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsLocal,
                                                 {srcDir},
                                                 dstRoot,
                                                 flags,
                                                 false,
                                                 kSpeedLimit,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start per-item directory copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    FolderWindow::FileOperationState::Task* task = state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
    const bool completed                         = state.taskA.has_value() && state.completedTasks.find(state.taskA.value()) != state.completedTasks.end();

    if (state.stepState == 1)
    {
        if (! task || ! task->HasStarted())
        {
            return false;
        }

        state.markerTick = nowTick;
        state.stepState  = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        if (task)
        {
            size_t inFlightCount = 0;
            {
                std::scoped_lock lock(task->_inFlightFilesMutex);
                inFlightCount = task->_inFlightFileCount;
            }

            if (inFlightCount <= 1u)
            {
                if (state.markerTick != 0 && nowTick >= state.markerTick && (nowTick - state.markerTick) > 15'000ull)
                {
                    Fail(L"Per-item directory copy: expected >1 in-flight entries but did not observe them.");
                    return true;
                }
                return false;
            }
        }

        state.stepState = 3;
        return false;
    }

    if (! completed)
    {
        return false;
    }

    const auto it = state.completedTasks.find(state.taskA.value());
    if (it == state.completedTasks.end())
    {
        return false;
    }

    if (FAILED(it->second.hr))
    {
        Fail(std::format(L"Per-item directory copy task failed: 0x{:08X}.", static_cast<unsigned long>(it->second.hr)));
        return true;
    }

    const std::filesystem::path dstCopiedDir = dstRoot / srcDir.filename();
    const size_t dstCount                    = CountFiles(dstCopiedDir);
    if (dstCount != static_cast<size_t>(kFileCount))
    {
        Fail(std::format(L"Per-item directory copy output mismatch: expected {} files, got {}.", kFileCount, dstCount));
        return true;
    }

    NextStep(state, SelfTestState::Step::Phase7_CopyItemsSingleFolderRecursiveParallelism);
    return false;
}
case SelfTestState::Step::Phase7_CopyItemsSingleFolderRecursiveParallelism:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(L"Phase7_CopyItemsSingleFolderRecursiveParallelism timed out.");
        return true;
    }

    struct RecordingCallback final : IFileSystemCallback
    {
        std::array<uint64_t, 16> streamIds{};
        size_t streamCount      = 0;
        uint64_t progressCount  = 0;
        uint64_t completedCount = 0;
        uint64_t completedBytes = 0;

        void RecordStream(uint64_t streamId) noexcept
        {
            for (size_t i = 0; i < streamCount; ++i)
            {
                if (streamIds[i] == streamId)
                {
                    return;
                }
            }

            if (streamCount < streamIds.size())
            {
                streamIds[streamCount++] = streamId;
            }
        }

        HRESULT STDMETHODCALLTYPE FileSystemProgress([[maybe_unused]] FileSystemOperation operationType,
                                                     [[maybe_unused]] unsigned long totalItems,
                                                     [[maybe_unused]] unsigned long completedItems,
                                                     [[maybe_unused]] uint64_t totalBytes,
                                                     uint64_t completedBytesValue,
                                                     const wchar_t* currentSourcePath,
                                                     [[maybe_unused]] const wchar_t* currentDestinationPath,
                                                     uint64_t currentItemTotalBytes,
                                                     [[maybe_unused]] uint64_t currentItemCompletedBytes,
                                                     [[maybe_unused]] FileSystemOptions* options,
                                                     uint64_t progressStreamId,
                                                     [[maybe_unused]] void* cookie) noexcept override
        {
            ++progressCount;
            completedBytes = (std::max)(completedBytes, completedBytesValue);
            if (currentSourcePath && currentItemTotalBytes > 0)
            {
                RecordStream(progressStreamId);
            }
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemItemCompleted([[maybe_unused]] FileSystemOperation operationType,
                                                          [[maybe_unused]] unsigned long itemIndex,
                                                          [[maybe_unused]] const wchar_t* sourcePath,
                                                          [[maybe_unused]] const wchar_t* destinationPath,
                                                          [[maybe_unused]] HRESULT status,
                                                          [[maybe_unused]] const FileSystemItemMutationResult* mutationResult,
                                                          [[maybe_unused]] FileSystemOptions* options,
                                                          [[maybe_unused]] void* cookie) noexcept override
        {
            ++completedCount;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemShouldCancel(BOOL* cancel, [[maybe_unused]] void* cookie) noexcept override
        {
            if (! cancel)
            {
                return E_POINTER;
            }
            *cancel = FALSE;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemIssue([[maybe_unused]] FileSystemOperation operationType,
                                                  [[maybe_unused]] const wchar_t* sourcePath,
                                                  [[maybe_unused]] const wchar_t* destinationPath,
                                                  [[maybe_unused]] HRESULT status,
                                                  FileSystemIssueAction* action,
                                                  IFileSystemBoundObject** expectedDestination,
                                                  [[maybe_unused]] FileSystemOptions* options,
                                                  [[maybe_unused]] void* cookie) noexcept override
        {
            if (! action || ! expectedDestination)
            {
                return E_POINTER;
            }
            *expectedDestination = nullptr;
            *action              = FileSystemIssueAction::Cancel;
            return S_OK;
        }
    };

    const std::filesystem::path srcRoot = state.tempRoot / L"copyitems-single-src";
    const std::filesystem::path dstRoot = state.tempRoot / L"copyitems-single-dst";
    const std::filesystem::path srcDir  = srcRoot / L"payload";
    std::filesystem::path nestedDir     = srcDir;
    // Exercise the recursive provider below its 128-level stack-safety ceiling while retaining
    // headroom for the provider and host callback frames on the default Windows worker stack.
    constexpr unsigned int kNestedDepth = 96u;
    for (unsigned int depth = 0; depth < kNestedDepth; ++depth)
    {
        nestedDir /= std::format(L"deep_{:02}_segment", depth);
    }

    constexpr int kFileCount    = 4;
    constexpr size_t kFileBytes = 512ull * 1024ull;

    static_cast<void>(SetPluginConfiguration(
        state.infoLocal.get(),
        R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048})json"));

    if (! RecreateEmptyDirectory(srcRoot) || ! RecreateEmptyDirectory(dstRoot) || ! RecreateEmptyDirectory(nestedDir))
    {
        Fail(L"CopyItems single-folder recursive parallelism failed to reset directories.");
        return true;
    }

    for (int i = 0; i < kFileCount; ++i)
    {
        if (! WriteTestFile(nestedDir / std::format(L"nested_{:02}.bin", i), kFileBytes))
        {
            Fail(L"CopyItems single-folder recursive parallelism failed to seed source files.");
            return true;
        }
    }

    RecordingCallback callback{};
    FileSystemOptions options{};
    options.sizeBytes = sizeof(FileSystemOptions);

    const std::array<const wchar_t*, 1> sources{srcDir.c_str()};
    const FileSystemFlags flags =
        static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);

    const ULONGLONG startedTick = GetTickCount64();
    const HRESULT hr =
        state.fsLocal->CopyItems(sources.data(), static_cast<unsigned long>(sources.size()), dstRoot.c_str(), flags, &options, &callback, nullptr);
    const uint64_t durationUs = (GetTickCount64() >= startedTick) ? (GetTickCount64() - startedTick) * 1000ull : 0ull;

    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemsSingleFolderRecursiveParallelismUs",
                      std::format(L"shape=single-selected-folder depth={}", kNestedDepth),
                      durationUs,
                      static_cast<uint64_t>(callback.streamCount),
                      static_cast<uint64_t>(kFileCount),
                      hr);
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemsSingleFolderProgressStreams",
                      std::format(L"shape=single-selected-folder depth={}", kNestedDepth),
                      static_cast<uint64_t>(callback.streamCount),
                      callback.progressCount,
                      callback.completedCount,
                      hr);
    Debug::Perf::Emit(L"FileOps.SelfTest.ClearflowSingleDeepFolderWorkerOccupancy",
                      std::format(L"api=CopyItems shape=single-selected-folder depth={}", kNestedDepth),
                      static_cast<uint64_t>(callback.streamCount),
                      callback.progressCount,
                      static_cast<uint64_t>(kFileCount),
                      hr);

    if (FAILED(hr))
    {
        Fail(std::format(L"CopyItems single-folder recursive parallelism copy failed: 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }

    const std::filesystem::path relativeNestedDir = nestedDir.lexically_relative(srcDir);
    const std::filesystem::path dstNestedDir      = dstRoot / srcDir.filename() / relativeNestedDir;
    const size_t dstCount                         = CountFiles(dstNestedDir);
    if (dstCount != static_cast<size_t>(kFileCount))
    {
        Fail(std::format(L"CopyItems single-folder recursive parallelism output mismatch: expected {} files, got {}.", kFileCount, dstCount));
        return true;
    }
    if (dstNestedDir.native().size() <= MAX_PATH)
    {
        Fail(std::format(L"CopyItems deep traversal fixture must exceed MAX_PATH; destination has {} characters.", dstNestedDir.native().size()));
        return true;
    }

    if (callback.completedCount != 1u)
    {
        Fail(std::format(L"CopyItems single-folder recursive parallelism expected one item-completed callback, got {}.", callback.completedCount));
        return true;
    }

    if (callback.streamCount <= 1u)
    {
        Fail(std::format(L"CopyItems(count==1) nested folder copy expected multiple progress streams, got {}.", callback.streamCount));
        return true;
    }

    const std::filesystem::path directDstRoot = state.tempRoot / L"copyitem-single-dst";
    const std::filesystem::path directDstDir  = directDstRoot / srcDir.filename();
    if (! RecreateEmptyDirectory(directDstRoot))
    {
        Fail(L"CopyItem single-folder recursive parallelism failed to reset destination directory.");
        return true;
    }

    RecordingCallback directCallback{};
    const ULONGLONG directStartedTick = GetTickCount64();
    const HRESULT directHr            = state.fsLocal->CopyItem(srcDir.c_str(), directDstDir.c_str(), flags, &options, &directCallback, nullptr);
    const uint64_t directDurationUs   = (GetTickCount64() >= directStartedTick) ? (GetTickCount64() - directStartedTick) * 1000ull : 0ull;

    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemSingleFolderRecursiveParallelismUs",
                      std::format(L"shape=single-selected-folder depth={}", kNestedDepth),
                      directDurationUs,
                      static_cast<uint64_t>(directCallback.streamCount),
                      static_cast<uint64_t>(kFileCount),
                      directHr);
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemSingleFolderProgressStreams",
                      std::format(L"shape=single-selected-folder depth={}", kNestedDepth),
                      static_cast<uint64_t>(directCallback.streamCount),
                      directCallback.progressCount,
                      directCallback.completedCount,
                      directHr);
    Debug::Perf::Emit(L"FileOps.SelfTest.ClearflowSingleDeepFolderWorkerOccupancy",
                      std::format(L"api=CopyItem shape=single-selected-folder depth={}", kNestedDepth),
                      static_cast<uint64_t>(directCallback.streamCount),
                      directCallback.progressCount,
                      static_cast<uint64_t>(kFileCount),
                      directHr);

    if (FAILED(directHr))
    {
        Fail(std::format(L"CopyItem single-folder recursive parallelism copy failed: 0x{:08X}.", static_cast<unsigned long>(directHr)));
        return true;
    }

    const std::filesystem::path directDstNestedDir = directDstDir / relativeNestedDir;
    const size_t directDstCount                    = CountFiles(directDstNestedDir);
    if (directDstCount != static_cast<size_t>(kFileCount))
    {
        Fail(std::format(L"CopyItem single-folder recursive parallelism output mismatch: expected {} files, got {}.", kFileCount, directDstCount));
        return true;
    }

    if (directCallback.completedCount != 1u)
    {
        Fail(std::format(L"CopyItem single-folder recursive parallelism expected one item-completed callback, got {}.", directCallback.completedCount));
        return true;
    }

    if (directCallback.streamCount <= 1u)
    {
        Fail(std::format(L"CopyItem nested folder copy expected multiple progress streams, got {}.", directCallback.streamCount));
        return true;
    }

    // I35 S2: before each directory level the walker checks the thread's remaining stack, so the same
    // tree copied from a thread with a small stack stops with ERROR_STACK_OVERFLOW instead of crashing.
    {
        const std::filesystem::path smallStackDstRoot = state.tempRoot / L"copyitem-small-stack-dst";
        const std::filesystem::path smallStackDstDir  = smallStackDstRoot / srcDir.filename();
        if (! RecreateEmptyDirectory(smallStackDstRoot))
        {
            Fail(L"CopyItem small-stack check failed to reset its destination directory.");
            return true;
        }
        struct SmallStackCopy final
        {
            IFileSystem* fileSystem       = nullptr;
            const wchar_t* source         = nullptr;
            const wchar_t* destination    = nullptr;
            FileSystemFlags flags         = FILESYSTEM_FLAG_NONE;
            FileSystemOptions* options    = nullptr;
            IFileSystemCallback* callback = nullptr;
            HRESULT hr                    = E_PENDING;
        };
        // The job, its paths and its callback live on the heap: a thread that does not end in time keeps
        // using them, so they are then left alive rather than freed under it.
        struct SmallStackJob final
        {
            RecordingCallback callback{};
            FileSystemOptions options{};
            std::wstring source;
            std::wstring destination;
            SmallStackCopy copy{};
        };
        std::unique_ptr<SmallStackJob> job(new (std::nothrow) SmallStackJob{});
        if (! job)
        {
            Fail(L"CopyItem small-stack check could not allocate its job.");
            return true;
        }
        job->options.sizeBytes = sizeof(FileSystemOptions);
        job->source            = srcDir.native();
        job->destination       = smallStackDstDir.native();
        job->copy              = SmallStackCopy{.fileSystem  = state.fsLocal.get(),
                                                .source      = job->source.c_str(),
                                                .destination = job->destination.c_str(),
                                                .flags       = flags,
                                                .options     = &job->options,
                                                .callback    = &job->callback};
        // 64 KiB above the walker's 128 KiB floor: the stop comes after a few levels whatever the build's
        // frame sizes (Debug or test-enabled Release), well before 96.
        constexpr SIZE_T kSmallStackBytes = 192u * 1024u;
        wil::unique_handle thread(CreateThread(nullptr,
                                               kSmallStackBytes,
                                               [](void* parameter) noexcept -> DWORD
        {
            auto* copy = static_cast<SmallStackCopy*>(parameter);
            copy->hr   = copy->fileSystem->CopyItem(copy->source, copy->destination, copy->flags, copy->options, copy->callback, nullptr);
            return 0u;
        },
                                               &job->copy,
                                               STACK_SIZE_PARAM_IS_A_RESERVATION,
                                               nullptr));
        if (! thread)
        {
            Fail(L"CopyItem small-stack check could not start a 192 KiB thread.");
            return true;
        }
        if (WaitForSingleObject(thread.get(), 60'000u) != WAIT_OBJECT_0)
        {
            static_cast<void>(job.release()); // still in use by the thread
            Fail(L"CopyItem small-stack check: the copy on a 192 KiB thread did not end within 60 seconds.");
            return true;
        }
        const SmallStackCopy& copy = job->copy;
        if (copy.hr != HRESULT_FROM_WIN32(ERROR_STACK_OVERFLOW))
        {
            Fail(std::format(L"CopyItem of a {}-level tree on a 192 KiB thread expected ERROR_STACK_OVERFLOW, got 0x{:08X}.",
                             kNestedDepth,
                             static_cast<unsigned long>(copy.hr)));
            return true;
        }
        Debug::Perf::Emit(
            L"FileOps.SelfTest.CopyItemSmallStackStops", std::format(L"depth={} stackBytes={}", kNestedDepth, kSmallStackBytes), 0u, 0u, 0u, copy.hr);
    }

    NextStep(state, SelfTestState::Step::Phase7_CopyItemsMultiRootUnevenRecursiveParallelism);
    return false;
}
case SelfTestState::Step::Phase7_CopyItemsMultiRootUnevenRecursiveParallelism:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(L"Phase7_CopyItemsMultiRootUnevenRecursiveParallelism timed out.");
        return true;
    }

    struct RecordingCallback final : IFileSystemCallback
    {
        std::wstring dominantNeedle;
        std::array<uint64_t, 16> dominantStreamIds{};
        size_t dominantStreamCount = 0;
        uint64_t progressCount     = 0;
        uint64_t dominantProgress  = 0;
        uint64_t completedCount    = 0;

        void RecordDominantStream(uint64_t streamId) noexcept
        {
            for (size_t i = 0; i < dominantStreamCount; ++i)
            {
                if (dominantStreamIds[i] == streamId)
                {
                    return;
                }
            }

            if (dominantStreamCount < dominantStreamIds.size())
            {
                dominantStreamIds[dominantStreamCount++] = streamId;
            }
        }

        HRESULT STDMETHODCALLTYPE FileSystemProgress([[maybe_unused]] FileSystemOperation operationType,
                                                     [[maybe_unused]] unsigned long totalItems,
                                                     [[maybe_unused]] unsigned long completedItems,
                                                     [[maybe_unused]] uint64_t totalBytes,
                                                     [[maybe_unused]] uint64_t completedBytes,
                                                     const wchar_t* currentSourcePath,
                                                     [[maybe_unused]] const wchar_t* currentDestinationPath,
                                                     uint64_t currentItemTotalBytes,
                                                     [[maybe_unused]] uint64_t currentItemCompletedBytes,
                                                     [[maybe_unused]] FileSystemOptions* options,
                                                     uint64_t progressStreamId,
                                                     [[maybe_unused]] void* cookie) noexcept override
        {
            ++progressCount;
            if (currentSourcePath && currentItemTotalBytes > 0 && ! dominantNeedle.empty())
            {
                const std::wstring_view sourceView{currentSourcePath};
                if (sourceView.find(std::wstring_view{dominantNeedle}) != std::wstring_view::npos)
                {
                    ++dominantProgress;
                    RecordDominantStream(progressStreamId);
                }
            }
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemItemCompleted([[maybe_unused]] FileSystemOperation operationType,
                                                          [[maybe_unused]] unsigned long itemIndex,
                                                          [[maybe_unused]] const wchar_t* sourcePath,
                                                          [[maybe_unused]] const wchar_t* destinationPath,
                                                          [[maybe_unused]] HRESULT status,
                                                          [[maybe_unused]] const FileSystemItemMutationResult* mutationResult,
                                                          [[maybe_unused]] FileSystemOptions* options,
                                                          [[maybe_unused]] void* cookie) noexcept override
        {
            ++completedCount;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemShouldCancel(BOOL* cancel, [[maybe_unused]] void* cookie) noexcept override
        {
            if (! cancel)
            {
                return E_POINTER;
            }
            *cancel = FALSE;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemIssue([[maybe_unused]] FileSystemOperation operationType,
                                                  [[maybe_unused]] const wchar_t* sourcePath,
                                                  [[maybe_unused]] const wchar_t* destinationPath,
                                                  [[maybe_unused]] HRESULT status,
                                                  FileSystemIssueAction* action,
                                                  IFileSystemBoundObject** expectedDestination,
                                                  [[maybe_unused]] FileSystemOptions* options,
                                                  [[maybe_unused]] void* cookie) noexcept override
        {
            if (! action || ! expectedDestination)
            {
                return E_POINTER;
            }
            *expectedDestination = nullptr;
            *action              = FileSystemIssueAction::Cancel;
            return S_OK;
        }
    };

    const std::filesystem::path srcRoot      = state.tempRoot / L"copyitems-multiroot-src";
    const std::filesystem::path dstRoot      = state.tempRoot / L"copyitems-multiroot-dst";
    const std::filesystem::path lightRootA   = srcRoot / L"light-a";
    const std::filesystem::path dominantRoot = srcRoot / L"dominant-b";
    const std::filesystem::path lightRootC   = srcRoot / L"light-c";
    const std::filesystem::path dominantDir  = dominantRoot / L"dominant-child";

    constexpr int kDominantFileCount = 6;
    constexpr size_t kDominantBytes  = 512ull * 1024ull;

    static_cast<void>(SetPluginConfiguration(
        state.infoLocal.get(),
        R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048})json"));

    if (! RecreateEmptyDirectory(srcRoot) || ! RecreateEmptyDirectory(dstRoot) || ! RecreateEmptyDirectory(lightRootA) ||
        ! RecreateEmptyDirectory(dominantDir) || ! RecreateEmptyDirectory(lightRootC))
    {
        Fail(L"CopyItems multi-root uneven recursive parallelism failed to reset directories.");
        return true;
    }

    if (! WriteTestFile(lightRootA / L"light-a.bin", 4096) || ! WriteTestFile(lightRootC / L"light-c.bin", 4096))
    {
        Fail(L"CopyItems multi-root uneven recursive parallelism failed to seed light roots.");
        return true;
    }

    for (int i = 0; i < kDominantFileCount; ++i)
    {
        if (! WriteTestFile(dominantDir / std::format(L"dominant_{:02}.bin", i), kDominantBytes))
        {
            Fail(L"CopyItems multi-root uneven recursive parallelism failed to seed dominant files.");
            return true;
        }
    }

    RecordingCallback callback{};
    callback.dominantNeedle = dominantDir.wstring();

    FileSystemOptions options{};
    options.sizeBytes = sizeof(FileSystemOptions);

    const std::array<const wchar_t*, 3> sources{lightRootA.c_str(), dominantRoot.c_str(), lightRootC.c_str()};
    const FileSystemFlags flags =
        static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);

    const ULONGLONG startedTick = GetTickCount64();
    const HRESULT hr =
        state.fsLocal->CopyItems(sources.data(), static_cast<unsigned long>(sources.size()), dstRoot.c_str(), flags, &options, &callback, nullptr);
    const uint64_t durationUs = (GetTickCount64() >= startedTick) ? (GetTickCount64() - startedTick) * 1000ull : 0ull;

    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemsMultiRootUnevenRecursiveParallelismUs",
                      L"shape=three-selected-folders-one-dominant-nested-subtree",
                      durationUs,
                      static_cast<uint64_t>(callback.dominantStreamCount),
                      static_cast<uint64_t>(kDominantFileCount),
                      hr);
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemsMultiRootDominantProgressStreams",
                      L"shape=three-selected-folders-one-dominant-nested-subtree",
                      static_cast<uint64_t>(callback.dominantStreamCount),
                      callback.dominantProgress,
                      callback.completedCount,
                      hr);

    if (FAILED(hr))
    {
        Fail(std::format(L"CopyItems multi-root uneven recursive parallelism copy failed: 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }

    const std::filesystem::path dstDominantDir = dstRoot / dominantRoot.filename() / dominantDir.filename();
    const size_t dstDominantCount              = CountFiles(dstDominantDir);
    if (dstDominantCount != static_cast<size_t>(kDominantFileCount))
    {
        Fail(std::format(
            L"CopyItems multi-root uneven recursive parallelism output mismatch: expected {} dominant files, got {}.", kDominantFileCount, dstDominantCount));
        return true;
    }

    if (callback.completedCount != sources.size())
    {
        Fail(std::format(
            L"CopyItems multi-root uneven recursive parallelism expected {} item-completed callbacks, got {}.", sources.size(), callback.completedCount));
        return true;
    }

    if (callback.dominantStreamCount <= 1u)
    {
        Fail(std::format(L"CopyItems multi-root uneven subtree expected multiple dominant progress streams, got {}.", callback.dominantStreamCount));
        return true;
    }

    NextStep(state, SelfTestState::Step::Phase7_CopyRecursiveParallelismMatrix);
    return false;
}
case SelfTestState::Step::Phase7_CopyRecursiveParallelismMatrix:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 240'000ull))
    {
        Fail(L"Phase7_CopyRecursiveParallelismMatrix timed out.");
        return true;
    }

    if (! SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve"})json"))
    {
        Fail(L"Copy recursive matrix could not configure manual copy/move concurrency four.");
        return true;
    }

    FileSystemOptions options{};
    options.sizeBytes = sizeof(FileSystemOptions);

    const FileSystemFlags copyFlags =
        static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);
    const auto elapsedUs = [](ULONGLONG startTick) noexcept -> uint64_t
    {
        const ULONGLONG endTick = GetTickCount64();
        return endTick >= startTick ? (endTick - startTick) * 1000ull : 0ull;
    };
    const auto emitShape =
        [&](const wchar_t* name, const wchar_t* shape, uint64_t durationUs, const FileOpsRecursiveProgressRecorder& callback, HRESULT hr) noexcept
    {
        std::scoped_lock lock(callback.mutex);
        Debug::Perf::Emit(name, shape, durationUs, static_cast<uint64_t>(callback.streamCount), static_cast<uint64_t>(callback.matchingStreamCount), hr);
    };

    constexpr int kLargeFileCount = 6;
    constexpr size_t kLargeBytes  = 512ull * 1024ull;

    const std::filesystem::path shallowSrcRoot = state.tempRoot / L"copy-matrix-shallow-src";
    const std::filesystem::path shallowDstRoot = state.tempRoot / L"copy-matrix-shallow-dst";
    const std::filesystem::path shallowPayload = shallowSrcRoot / L"payload";
    if (! RecreateEmptyDirectory(shallowPayload) || ! RecreateEmptyDirectory(shallowDstRoot))
    {
        Fail(L"Copy recursive matrix failed to reset shallow directories.");
        return true;
    }
    for (int i = 0; i < kLargeFileCount; ++i)
    {
        if (! WriteTestFile(shallowPayload / std::format(L"shallow_{:02}.bin", i), kLargeBytes))
        {
            Fail(L"Copy recursive matrix failed to seed shallow files.");
            return true;
        }
    }

    FileOpsRecursiveProgressRecorder shallowCallback{};
    const std::array<const wchar_t*, 1> shallowSources{shallowPayload.c_str()};
    ULONGLONG startedTick = GetTickCount64();
    HRESULT hr            = state.fsLocal->CopyItems(
        shallowSources.data(), static_cast<unsigned long>(shallowSources.size()), shallowDstRoot.c_str(), copyFlags, &options, &shallowCallback, nullptr);
    emitShape(L"FileOps.SelfTest.CopyRecursiveMatrixShallowFiles", L"shape=single-root-many-shallow-files", elapsedUs(startedTick), shallowCallback, hr);
    if (FAILED(hr))
    {
        Fail(std::format(L"Copy recursive matrix shallow copy failed: 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }
    if (CountFiles(shallowDstRoot / shallowPayload.filename()) != static_cast<size_t>(kLargeFileCount))
    {
        Fail(L"Copy recursive matrix shallow copy output mismatch.");
        return true;
    }
    if (shallowCallback.streamCount <= 1u)
    {
        Fail(std::format(L"Copy recursive matrix shallow copy expected multiple streams, got {}.", shallowCallback.streamCount));
        return true;
    }

    const std::filesystem::path dominantSrcRoot = state.tempRoot / L"copy-matrix-dominant-src";
    const std::filesystem::path dominantDstRoot = state.tempRoot / L"copy-matrix-dominant-dst";
    const std::filesystem::path dominantPayload = dominantSrcRoot / L"payload";
    const std::filesystem::path dominantA       = dominantPayload / L"child-a";
    const std::filesystem::path dominantB       = dominantPayload / L"child-b" / L"dominant";
    const std::filesystem::path dominantC       = dominantPayload / L"child-c";
    if (! RecreateEmptyDirectory(dominantA) || ! RecreateEmptyDirectory(dominantB) || ! RecreateEmptyDirectory(dominantC) ||
        ! RecreateEmptyDirectory(dominantDstRoot))
    {
        Fail(L"Copy recursive matrix failed to reset dominant directories.");
        return true;
    }
    if (! WriteTestFile(dominantA / L"a.bin", 4096) || ! WriteTestFile(dominantC / L"c.bin", 4096))
    {
        Fail(L"Copy recursive matrix failed to seed light dominant siblings.");
        return true;
    }
    for (int i = 0; i < kLargeFileCount; ++i)
    {
        if (! WriteTestFile(dominantB / std::format(L"dominant_{:02}.bin", i), kLargeBytes))
        {
            Fail(L"Copy recursive matrix failed to seed dominant child files.");
            return true;
        }
    }

    FileOpsRecursiveProgressRecorder dominantCallback{};
    dominantCallback.matchingNeedle = dominantB.wstring();
    startedTick                     = GetTickCount64();
    hr                              = state.fsLocal->CopyItem(
        dominantPayload.c_str(), (dominantDstRoot / dominantPayload.filename()).c_str(), copyFlags, &options, &dominantCallback, nullptr);
    emitShape(L"FileOps.SelfTest.CopyRecursiveMatrixDominantSubtree",
              L"shape=single-root-several-child-dirs-one-dominant",
              elapsedUs(startedTick),
              dominantCallback,
              hr);
    if (FAILED(hr))
    {
        Fail(std::format(L"Copy recursive matrix dominant subtree copy failed: 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }
    if (CountFilesRecursive(dominantDstRoot / dominantPayload.filename()) != static_cast<size_t>(kLargeFileCount + 2))
    {
        Fail(L"Copy recursive matrix dominant subtree output mismatch.");
        return true;
    }
    if (dominantCallback.matchingStreamCount <= 1u)
    {
        Fail(std::format(L"Copy recursive matrix dominant subtree expected multiple matching streams, got {}.", dominantCallback.matchingStreamCount));
        return true;
    }

    const std::filesystem::path reparseSrcRoot    = state.tempRoot / L"copy-matrix-reparse-src";
    const std::filesystem::path reparseDstRoot    = state.tempRoot / L"copy-matrix-reparse-dst";
    const std::filesystem::path reparsePayload    = reparseSrcRoot / L"payload";
    const std::filesystem::path reparseTarget     = state.tempRoot / L"copy-matrix-reparse-target";
    const std::filesystem::path reparseLink       = reparsePayload / L"target-link";
    const std::filesystem::path copiedReparseLink = reparseDstRoot / reparsePayload.filename() / reparseLink.filename();
    if (! RecreateEmptyDirectory(reparsePayload) || ! RecreateEmptyDirectory(reparseDstRoot) || ! RecreateEmptyDirectory(reparseTarget))
    {
        Fail(L"Copy recursive matrix failed to reset reparse directories.");
        return true;
    }
    if (! WriteTestFile(reparsePayload / L"before-link.bin", 4096) || ! WriteTestFile(reparseTarget / L"target.bin", 4096))
    {
        Fail(L"Copy recursive matrix failed to seed reparse files.");
        return true;
    }
    // Case ownership admission is separate from RemoveAll's no-follow traversal;
    // admit the guarded link leaf while refusing reparse points in its parents.
    const auto retireLink = [](const std::filesystem::path& link) noexcept
    {
        std::error_code ec;
        return Common::Testing::RequireSandboxedExposureTarget(link, ec) && SelfTest::RemoveAll(link);
    };
    bool linksRetired            = false;
    const auto retireLinksOnExit = wil::scope_exit([&]() noexcept
    {
        if (! linksRetired)
        {
            const bool sourceRetired = retireLink(reparseLink);
            const bool copyRetired   = retireLink(copiedReparseLink);
            if (! sourceRetired || ! copyRetired)
            {
                AppendLog(L"Copy recursive matrix could not retire its owned reparse links without following them.");
                if (! state.phaseFailed)
                    Fail(L"Copy recursive matrix could not retire its owned reparse links without following them.");
            }
        }
    });
    if (! TryCreateJunction(reparseLink, reparseTarget))
    {
        Fail(L"Copy recursive matrix failed to create a reparse work item.");
        return true;
    }

    FileOpsRecursiveProgressRecorder reparseCallback{};
    startedTick = GetTickCount64();
    hr = state.fsLocal->CopyItem(reparsePayload.c_str(), (reparseDstRoot / reparsePayload.filename()).c_str(), copyFlags, &options, &reparseCallback, nullptr);
    emitShape(L"FileOps.SelfTest.CopyRecursiveMatrixReparsePoint", L"shape=single-root-child-reparse-copyreparse", elapsedUs(startedTick), reparseCallback, hr);
    if (FAILED(hr))
    {
        Fail(std::format(L"Copy recursive matrix reparse copy failed: 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }
    const std::optional<DWORD> copiedReparseTag = TryGetReparseTag(copiedReparseLink);
    if (! copiedReparseTag.has_value() || (copiedReparseTag.value() != IO_REPARSE_TAG_MOUNT_POINT && copiedReparseTag.value() != IO_REPARSE_TAG_SYMLINK))
    {
        Fail(L"Copy recursive matrix did not preserve the child reparse point with Preserve policy.");
        return true;
    }
    const bool sourceRetired = retireLink(reparseLink);
    const bool copyRetired   = retireLink(copiedReparseLink);
    linksRetired             = sourceRetired && copyRetired;
    if (! linksRetired || ! FilesEqualBytes(reparsePayload / L"before-link.bin", reparseTarget / L"target.bin") ||
        ! FilesEqualBytes(reparsePayload / L"before-link.bin", reparseDstRoot / reparsePayload.filename() / L"before-link.bin"))
    {
        Fail(L"Copy recursive matrix could not retire its owned links while preserving source, target, and copied canary bytes.");
        return true;
    }

    const std::filesystem::path mixedSrcRoot = state.tempRoot / L"copy-matrix-mixed-src";
    const std::filesystem::path mixedDstRoot = state.tempRoot / L"copy-matrix-mixed-dst";
    const std::filesystem::path mixedFolderA = mixedSrcRoot / L"folder-a";
    const std::filesystem::path mixedHeavy   = mixedFolderA / L"nested-heavy";
    const std::filesystem::path mixedFolderB = mixedSrcRoot / L"folder-b";
    const std::filesystem::path mixedFileA   = mixedSrcRoot / L"root-a.bin";
    if (! RecreateEmptyDirectory(mixedHeavy) || ! RecreateEmptyDirectory(mixedFolderB) || ! RecreateEmptyDirectory(mixedDstRoot))
    {
        Fail(L"Copy recursive matrix failed to reset mixed source directories.");
        return true;
    }
    if (! WriteTestFile(mixedFolderB / L"small.bin", 4096) || ! WriteTestFile(mixedFileA, 4096))
    {
        Fail(L"Copy recursive matrix failed to seed mixed roots.");
        return true;
    }
    for (int i = 0; i < 4; ++i)
    {
        if (! WriteTestFile(mixedHeavy / std::format(L"mixed_{:02}.bin", i), kLargeBytes))
        {
            Fail(L"Copy recursive matrix failed to seed mixed heavy files.");
            return true;
        }
    }

    FileOpsRecursiveProgressRecorder mixedCallback{};
    mixedCallback.matchingNeedle = mixedHeavy.wstring();
    const std::array<const wchar_t*, 3> mixedSources{mixedFolderA.c_str(), mixedFileA.c_str(), mixedFolderB.c_str()};
    startedTick = GetTickCount64();
    hr          = state.fsLocal->CopyItems(
        mixedSources.data(), static_cast<unsigned long>(mixedSources.size()), mixedDstRoot.c_str(), copyFlags, &options, &mixedCallback, nullptr);
    emitShape(L"FileOps.SelfTest.CopyRecursiveMatrixMixedRoots", L"shape=batch-folders-and-files", elapsedUs(startedTick), mixedCallback, hr);
    if (FAILED(hr))
    {
        Fail(std::format(L"Copy recursive matrix mixed roots copy failed: 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }
    if (CountFilesRecursive(mixedDstRoot) != 6u)
    {
        Fail(L"Copy recursive matrix mixed roots output mismatch.");
        return true;
    }
    if (mixedCallback.completedCount != mixedSources.size())
    {
        Fail(std::format(L"Copy recursive matrix mixed roots expected {} completions, got {}.", mixedSources.size(), mixedCallback.completedCount));
        return true;
    }
    if (mixedCallback.matchingStreamCount <= 1u)
    {
        Fail(std::format(L"Copy recursive matrix mixed roots expected multiple heavy-folder streams, got {}.", mixedCallback.matchingStreamCount));
        return true;
    }

    const std::filesystem::path nestedOneSrcRoot = state.tempRoot / L"copy-matrix-nested-one-src";
    const std::filesystem::path nestedOneDstRoot = state.tempRoot / L"copy-matrix-nested-one-dst";
    std::array<std::filesystem::path, 4> nestedOneSources{};
    if (! RecreateEmptyDirectory(nestedOneSrcRoot) || ! RecreateEmptyDirectory(nestedOneDstRoot))
    {
        Fail(L"Copy recursive matrix failed to reset nested-concurrency-one directories.");
        return true;
    }
    for (size_t rootIndex = 0; rootIndex < nestedOneSources.size(); ++rootIndex)
    {
        const std::filesystem::path root  = nestedOneSrcRoot / std::format(L"root-{}", rootIndex);
        const std::filesystem::path heavy = root / L"nested-heavy";
        nestedOneSources[rootIndex]       = root;
        if (! RecreateEmptyDirectory(heavy))
        {
            Fail(L"Copy recursive matrix failed to create nested-concurrency-one source.");
            return true;
        }
        for (int fileIndex = 0; fileIndex < 3; ++fileIndex)
        {
            if (! WriteTestFile(heavy / std::format(L"nested_one_{}_{:02}.bin", rootIndex, fileIndex), kLargeBytes))
            {
                Fail(L"Copy recursive matrix failed to seed nested-concurrency-one files.");
                return true;
            }
        }
    }

    std::array<const wchar_t*, 4> nestedOneSourcePtrs{};
    for (size_t index = 0; index < nestedOneSources.size(); ++index)
    {
        nestedOneSourcePtrs[index] = nestedOneSources[index].c_str();
    }
    FileOpsRecursiveProgressRecorder nestedOneCallback{};
    nestedOneCallback.matchingNeedle = (nestedOneSources[0] / L"nested-heavy").wstring();
    startedTick                      = GetTickCount64();
    hr                               = state.fsLocal->CopyItems(nestedOneSourcePtrs.data(),
                                                                static_cast<unsigned long>(nestedOneSourcePtrs.size()),
                                                                nestedOneDstRoot.c_str(),
                                                                copyFlags,
                                                                &options,
                                                                &nestedOneCallback,
                                                                nullptr);
    emitShape(
        L"FileOps.SelfTest.CopyRecursiveMatrixNestedConcurrencyOne", L"shape=four-roots-spare-budget-zero", elapsedUs(startedTick), nestedOneCallback, hr);
    if (FAILED(hr))
    {
        Fail(std::format(L"Copy recursive matrix nested-concurrency-one copy failed: 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }
    if (CountFilesRecursive(nestedOneDstRoot) != 12u)
    {
        Fail(L"Copy recursive matrix nested-concurrency-one output mismatch.");
        return true;
    }
    if (nestedOneCallback.completedCount != nestedOneSourcePtrs.size())
    {
        Fail(std::format(
            L"Copy recursive matrix nested-concurrency-one expected {} completions, got {}.", nestedOneSourcePtrs.size(), nestedOneCallback.completedCount));
        return true;
    }
    if (nestedOneCallback.matchingStreamCount != 1u)
    {
        Fail(std::format(L"Copy recursive matrix nested-concurrency-one expected one matching stream for the spare-budget-zero subtree, got {}.",
                         nestedOneCallback.matchingStreamCount));
        return true;
    }

    // Bulk CopyItems must report each selected root's own receipt even when a prior
    // root has already published. Both target directories exist before the call, so
    // the good root's receipt is based on child publication facts, not root staging.
    wil::com_ptr<IFileSystemIO> localIo;
    if (FAILED(state.fsLocal->QueryInterface(IID_PPV_ARGS(localIo.addressof()))) || ! localIo)
    {
        Fail(L"Copy recursive matrix bulk receipt checks could not query local IFileSystemIO.");
        return true;
    }
    constexpr std::string_view faultCopySentinel = "existing-copy-sentinel";
    const std::string goodCopyBytes(256u * 1024u, 'G');
    const std::string faultCopyBytes(256u * 1024u, 'F');
    constexpr std::array<std::wstring_view, 4u> copyHookNames{{kSelfTestEnvStagedCopyPromoteFailPath,
                                                               kSelfTestEnvStagedCopyPromoteFailFired,
                                                               kSelfTestEnvAbortOwnedStageUnknownPath,
                                                               kSelfTestEnvAbortOwnedStageUnknownFired}};
    std::array<std::optional<std::wstring>, copyHookNames.size()> copyHookEnvironmentBefore{};
    const auto captureEnvironment = [](std::wstring_view name) noexcept -> std::optional<std::wstring>
    {
        const std::wstring key(name);
        SetLastError(ERROR_SUCCESS);
        const DWORD required = GetEnvironmentVariableW(key.c_str(), nullptr, 0u);
        if (required == 0u)
        {
            return GetLastError() == ERROR_ENVVAR_NOT_FOUND ? std::nullopt : std::optional<std::wstring>(std::wstring{});
        }
        std::wstring value(required, L'\0');
        const DWORD written = GetEnvironmentVariableW(key.c_str(), value.data(), required);
        if (written == 0u || written >= required)
            return std::nullopt;
        value.resize(written);
        return value;
    };
    for (size_t index = 0u; index < copyHookNames.size(); ++index)
        copyHookEnvironmentBefore[index] = captureEnvironment(copyHookNames[index]);
    auto restoreCopyHookEnvironment = wil::scope_exit([&]() noexcept
    {
        bool restored = true;
        for (size_t index = 0u; index < copyHookNames.size(); ++index)
        {
            const wchar_t* value = copyHookEnvironmentBefore[index].has_value() ? copyHookEnvironmentBefore[index]->c_str() : nullptr;
            restored             = SetEnvironmentVariableW(std::wstring(copyHookNames[index]).c_str(), value) != FALSE && restored;
        }
        if (! restored)
            Fail(L"Copy recursive matrix could not restore the staged-copy failure hook environment.");
    });
    const auto clearCopyHooks       = [&]() noexcept
    {
        bool cleared = true;
        for (const auto name : copyHookNames)
            cleared = SetEnvironmentVariableW(std::wstring(name).c_str(), nullptr) != FALSE && cleared;
        return cleared;
    };
    if (! clearCopyHooks())
    {
        Fail(L"Copy recursive matrix could not establish manual concurrency or clear staged-copy hooks.");
        return true;
    }

    for (const unsigned int concurrency : {1u, 4u})
    {
        const std::filesystem::path root                 = state.tempRoot / std::format(L"copy-matrix-bulk-copy-receipt-{}", concurrency);
        const std::filesystem::path sourceRoot           = root / L"source";
        const std::filesystem::path goodSourceRoot       = sourceRoot / L"good-root";
        const std::filesystem::path faultSourceRoot      = sourceRoot / L"fault-root";
        const std::filesystem::path destinationRoot      = root / L"destination";
        const std::filesystem::path goodDestinationRoot  = destinationRoot / L"good-root";
        const std::filesystem::path faultDestinationRoot = destinationRoot / L"fault-root";
        const std::filesystem::path goodSource           = goodSourceRoot / L"good.bin";
        const std::filesystem::path goodDestination      = goodDestinationRoot / L"good.bin";
        const std::filesystem::path faultSource          = faultSourceRoot / L"fault.txt";
        const std::filesystem::path faultDestination     = faultDestinationRoot / L"fault.txt";
        auto cleanupRoot                                 = wil::scope_exit([&]() noexcept
        {
            const bool hooksCleared = clearCopyHooks();
            std::error_code cleanupError;
            std::filesystem::remove_all(root, cleanupError);
            if (! hooksCleared || cleanupError)
                Fail(std::format(
                    L"Bulk Copy receipt fallback cleanup failed (cap={}, hooksCleared={}, error={}).", concurrency, hooksCleared, cleanupError.value()));
        });
        if (! RecreateEmptyDirectory(goodSourceRoot) || ! RecreateEmptyDirectory(faultSourceRoot) || ! RecreateEmptyDirectory(goodDestinationRoot) ||
            ! RecreateEmptyDirectory(faultDestinationRoot) || ! WriteFileTextFsIo(localIo, goodSource, goodCopyBytes) ||
            ! WriteFileTextFsIo(localIo, faultSource, faultCopyBytes) || ! WriteFileTextFsIo(localIo, faultDestination, faultCopySentinel) ||
            ! SetEnvironmentVariableW(kSelfTestEnvStagedCopyPromoteFailPath.data(), faultDestination.c_str()) ||
            ! SetEnvironmentVariableW(kSelfTestEnvStagedCopyPromoteFailFired.data(), nullptr) ||
            ! SetEnvironmentVariableW(kSelfTestEnvAbortOwnedStageUnknownPath.data(), faultDestination.c_str()) ||
            ! SetEnvironmentVariableW(kSelfTestEnvAbortOwnedStageUnknownFired.data(), nullptr))
        {
            Fail(L"Copy recursive matrix bulk receipt fixture could not seed both existing root destinations or arm its exact fault hooks.");
            return true;
        }

        FileSystemOptions bulkCopyOptions{};
        bulkCopyOptions.sizeBytes              = sizeof(bulkCopyOptions);
        bulkCopyOptions.copyMoveMaxConcurrency = concurrency;
        FileOpsRecursiveProgressRecorder bulkCopyCallback{};
        bulkCopyCallback.callerThreadId = GetCurrentThreadId();
        bulkCopyCallback.matchingNeedle = faultSourceRoot.wstring();
        const std::array<const wchar_t*, 2u> bulkCopySources{{goodSourceRoot.c_str(), faultSourceRoot.c_str()}};
        const ULONGLONG bulkCopyStarted = GetTickCount64();
        const HRESULT bulkCopyHr        = state.fsLocal->CopyItems(
            bulkCopySources.data(),
            static_cast<unsigned long>(bulkCopySources.size()),
            destinationRoot.c_str(),
            static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR),
            &bulkCopyOptions,
            &bulkCopyCallback,
            nullptr);
        emitShape(concurrency == 1u ? L"FileOps.SelfTest.CopyRecursiveMatrixBulkReceiptSequential" : L"FileOps.SelfTest.CopyRecursiveMatrixBulkReceiptParallel",
                  concurrency == 1u ? L"shape=two-directory-roots;manual-cap=1;good-before-fault" : L"shape=two-directory-roots;manual-cap=4;good-and-fault",
                  elapsedUs(bulkCopyStarted),
                  bulkCopyCallback,
                  bulkCopyHr);

        bool receiptsValid  = false;
        bool workerProgress = false;
        {
            std::scoped_lock lock(bulkCopyCallback.mutex);
            receiptsValid =
                bulkCopyCallback.completedCount == 2u && bulkCopyCallback.itemCompletionCounts[0] == 1u && bulkCopyCallback.itemCompletionCounts[1] == 1u &&
                bulkCopyCallback.itemMutationResults[0].has_value() && bulkCopyCallback.itemMutationResults[1].has_value() &&
                bulkCopyCallback.itemCompletedStatuses[0] == S_OK && bulkCopyCallback.itemCompletedStatuses[1] == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) &&
                bulkCopyCallback.itemMutationResults[0]->outcomeKnown == TRUE && bulkCopyCallback.itemMutationResults[0]->mutationCommitted == TRUE &&
                bulkCopyCallback.itemMutationResults[0]->originalStillPresent == TRUE &&
                bulkCopyCallback.itemMutationResults[0]->ownedStageDisposition == FileSystemOwnedStageDisposition::NotApplicable &&
                bulkCopyCallback.itemMutationResults[1]->outcomeKnown == TRUE && bulkCopyCallback.itemMutationResults[1]->mutationCommitted == FALSE &&
                bulkCopyCallback.itemMutationResults[1]->originalStillPresent == TRUE &&
                bulkCopyCallback.itemMutationResults[1]->ownedStageDisposition == FileSystemOwnedStageDisposition::Unknown &&
                bulkCopyCallback.matchingProgress > 0u;
            for (size_t index = 2u; index < bulkCopyCallback.itemCompletionCounts.size(); ++index)
                receiptsValid = receiptsValid && bulkCopyCallback.itemCompletionCounts[index] == 0u;
            workerProgress = bulkCopyCallback.matchingProgressOnOtherThread;
        }
        std::string observedGoodBytes;
        std::string observedFaultBytes;
        size_t retainedFaultStages = 0u;
        std::error_code stageError;
        for (std::filesystem::directory_iterator it(faultDestinationRoot, stageError), end; ! stageError && it != end; it.increment(stageError))
            if (IsStageLeafOfFinalForSelfTest(it->path().filename().native(), faultDestination.filename().native()))
                ++retainedFaultStages;
        std::string observedFaultSourceBytes;
        const bool copyOutputsValid    = ReadFileTextFsIo(localIo, goodDestination, observedGoodBytes) && observedGoodBytes == goodCopyBytes &&
                                         ReadFileTextFsIo(localIo, faultDestination, observedFaultBytes) && observedFaultBytes == faultCopySentinel &&
                                         ReadFileTextFsIo(localIo, faultSource, observedFaultSourceBytes) && observedFaultSourceBytes == faultCopyBytes &&
                                         FilesEqualBytes(goodSource, goodDestination) && ! stageError && retainedFaultStages == 1u;
        const bool callbackThreadValid = concurrency == 1u ? ! workerProgress : workerProgress;
        if (bulkCopyHr != HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) || ! receiptsValid || ! callbackThreadValid || ! copyOutputsValid ||
            GetEnvVarTrimmed(kSelfTestEnvStagedCopyPromoteFailFired) != L"1" || GetEnvVarTrimmed(kSelfTestEnvAbortOwnedStageUnknownFired) != L"1")
        {
            Fail(std::format(L"Bulk Copy root receipts failed (cap={}, hr=0x{:08X}, receipts={}, workerProgress={}, outputs={}, retainedStages={}).",
                             concurrency,
                             static_cast<unsigned long>(bulkCopyHr),
                             receiptsValid,
                             callbackThreadValid,
                             copyOutputsValid,
                             retainedFaultStages));
            return true;
        }
        std::error_code cleanupError;
        std::filesystem::remove_all(root, cleanupError);
        if (cleanupError || std::filesystem::exists(root, cleanupError) || cleanupError || ! clearCopyHooks())
        {
            Fail(L"Bulk Copy receipt fixture failed explicit cleanup of its source, destination, or retained child stage.");
            return true;
        }
        cleanupRoot.release();
    }

    // Native MoveItems needs per-root receipt isolation: the first root commits,
    // the second is refused by its existing destination, and the third is absent.
    for (const unsigned int concurrency : {1u, 4u})
    {
        const std::filesystem::path root               = state.tempRoot / std::format(L"copy-matrix-bulk-move-receipt-{}", concurrency);
        const std::filesystem::path sourceRoot         = root / L"source";
        const std::filesystem::path destinationRoot    = root / L"destination";
        const std::filesystem::path goodSource         = sourceRoot / L"good.bin";
        const std::filesystem::path faultSource        = sourceRoot / L"fault.bin";
        const std::filesystem::path missingSource      = sourceRoot / L"missing.bin";
        const std::filesystem::path goodDestination    = destinationRoot / L"good.bin";
        const std::filesystem::path faultDestination   = destinationRoot / L"fault.bin";
        const std::filesystem::path missingDestination = destinationRoot / L"missing.bin";
        auto cleanupRoot                               = wil::scope_exit([&]() noexcept
        {
            std::error_code cleanupError;
            std::filesystem::remove_all(root, cleanupError);
            if (cleanupError)
                Fail(std::format(L"Bulk Move receipt fallback cleanup failed (cap={}, error={}).", concurrency, cleanupError.value()));
        });
        if (! RecreateEmptyDirectory(sourceRoot) || ! RecreateEmptyDirectory(destinationRoot) || ! WriteFileTextFsIo(localIo, goodSource, goodCopyBytes) ||
            ! WriteFileTextFsIo(localIo, faultSource, faultCopyBytes) || ! WriteFileTextFsIo(localIo, missingSource, "seed-before-missing-source") ||
            ! WriteFileTextFsIo(localIo, faultDestination, faultCopySentinel))
        {
            Fail(L"MoveItems recursive matrix receipt fixture could not seed its source leaves and existing fault destination.");
            return true;
        }
        std::error_code removeMissingError;
        const bool removedMissingSource = std::filesystem::remove(missingSource, removeMissingError);
        if (removeMissingError || ! removedMissingSource || std::filesystem::exists(missingSource, removeMissingError) || removeMissingError)
        {
            Fail(L"MoveItems recursive matrix could not explicitly remove its seeded missing-source leaf.");
            return true;
        }

        FileSystemOptions bulkMoveOptions{};
        bulkMoveOptions.sizeBytes              = sizeof(bulkMoveOptions);
        bulkMoveOptions.copyMoveMaxConcurrency = concurrency;
        FileOpsRecursiveProgressRecorder bulkMoveCallback{};
        bulkMoveCallback.callerThreadId = GetCurrentThreadId();
        const std::array<const wchar_t*, 3u> bulkMoveSources{{goodSource.c_str(), missingSource.c_str(), faultSource.c_str()}};
        const ULONGLONG bulkMoveStarted = GetTickCount64();
        const HRESULT bulkMoveHr        = state.fsLocal->MoveItems(bulkMoveSources.data(),
                                                                   static_cast<unsigned long>(bulkMoveSources.size()),
                                                                   destinationRoot.c_str(),
                                                                   FILESYSTEM_FLAG_CONTINUE_ON_ERROR,
                                                                   &bulkMoveOptions,
                                                                   &bulkMoveCallback,
                                                                   nullptr);
        emitShape(concurrency == 1u ? L"FileOps.SelfTest.CopyRecursiveMatrixBulkMoveReceiptSequential"
                                    : L"FileOps.SelfTest.CopyRecursiveMatrixBulkMoveReceiptParallel",
                  concurrency == 1u ? L"shape=three-leaf-roots;manual-cap=1;good-before-missing-and-conflict"
                                    : L"shape=three-leaf-roots;manual-cap=4;good-missing-and-conflict",
                  elapsedUs(bulkMoveStarted),
                  bulkMoveCallback,
                  bulkMoveHr);

        bool receiptsValid = false;
        {
            std::scoped_lock lock(bulkMoveCallback.mutex);
            receiptsValid =
                bulkMoveCallback.completedCount == 3u && bulkMoveCallback.itemCompletionCounts[0] == 1u && bulkMoveCallback.itemCompletionCounts[1] == 1u &&
                bulkMoveCallback.itemCompletionCounts[2] == 1u && bulkMoveCallback.itemMutationResults[0].has_value() &&
                bulkMoveCallback.itemMutationResults[1].has_value() && bulkMoveCallback.itemMutationResults[2].has_value() &&
                bulkMoveCallback.itemCompletedStatuses[0] == S_OK &&
                (bulkMoveCallback.itemCompletedStatuses[1] == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) ||
                 bulkMoveCallback.itemCompletedStatuses[1] == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)) &&
                (bulkMoveCallback.itemCompletedStatuses[2] == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) ||
                 bulkMoveCallback.itemCompletedStatuses[2] == HRESULT_FROM_WIN32(ERROR_FILE_EXISTS)) &&
                bulkMoveCallback.itemMutationResults[0]->outcomeKnown == TRUE && bulkMoveCallback.itemMutationResults[0]->mutationCommitted == TRUE &&
                bulkMoveCallback.itemMutationResults[0]->originalStillPresent == FALSE &&
                bulkMoveCallback.itemMutationResults[0]->ownedStageDisposition == FileSystemOwnedStageDisposition::NotApplicable &&
                bulkMoveCallback.itemMutationResults[1]->outcomeKnown == TRUE && bulkMoveCallback.itemMutationResults[1]->mutationCommitted == FALSE &&
                bulkMoveCallback.itemMutationResults[1]->originalStillPresent == TRUE &&
                bulkMoveCallback.itemMutationResults[1]->ownedStageDisposition == FileSystemOwnedStageDisposition::NotApplicable &&
                bulkMoveCallback.itemMutationResults[2]->outcomeKnown == TRUE && bulkMoveCallback.itemMutationResults[2]->mutationCommitted == FALSE &&
                bulkMoveCallback.itemMutationResults[2]->originalStillPresent == TRUE &&
                bulkMoveCallback.itemMutationResults[2]->ownedStageDisposition == FileSystemOwnedStageDisposition::NotApplicable;
            for (size_t index = 3u; index < bulkMoveCallback.itemCompletionCounts.size(); ++index)
                receiptsValid = receiptsValid && bulkMoveCallback.itemCompletionCounts[index] == 0u;
        }
        std::string observedGoodBytes;
        std::string observedFaultBytes;
        std::string observedFaultSourceBytes;
        const bool moveOutputsValid = ! std::filesystem::exists(goodSource) && ReadFileTextFsIo(localIo, goodDestination, observedGoodBytes) &&
                                      observedGoodBytes == goodCopyBytes && std::filesystem::exists(faultSource) &&
                                      ReadFileTextFsIo(localIo, faultSource, observedFaultSourceBytes) && observedFaultSourceBytes == faultCopyBytes &&
                                      ReadFileTextFsIo(localIo, faultDestination, observedFaultBytes) && observedFaultBytes == faultCopySentinel &&
                                      ! std::filesystem::exists(missingSource) && ! std::filesystem::exists(missingDestination);
        if (bulkMoveHr != HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) || ! receiptsValid || ! moveOutputsValid)
        {
            Fail(std::format(L"Bulk Move root receipts failed (cap={}, hr=0x{:08X}, receipts={}, outputs={}).",
                             concurrency,
                             static_cast<unsigned long>(bulkMoveHr),
                             receiptsValid,
                             moveOutputsValid));
            return true;
        }
        std::error_code cleanupError;
        std::filesystem::remove_all(root, cleanupError);
        if (cleanupError || std::filesystem::exists(root, cleanupError) || cleanupError)
        {
            Fail(L"Bulk Move receipt fixture failed explicit cleanup of its source and destination tree.");
            return true;
        }
        cleanupRoot.release();
    }

    // MoveItem's one-item path must expose the same known no-commit source truth without
    // the batch scheduler or an operation-control object participating.
    {
        const std::filesystem::path root               = state.tempRoot / L"copy-matrix-single-move-missing-receipt";
        const std::filesystem::path sourceRoot         = root / L"source";
        const std::filesystem::path destinationRoot    = root / L"destination";
        const std::filesystem::path missingSource      = sourceRoot / L"missing.bin";
        const std::filesystem::path missingDestination = destinationRoot / L"missing.bin";
        auto cleanupRoot                               = wil::scope_exit([&]() noexcept
        {
            std::error_code cleanupError;
            std::filesystem::remove_all(root, cleanupError);
            if (cleanupError)
                Fail(std::format(L"Single Move missing-source fallback cleanup failed (error={}).", cleanupError.value()));
        });
        if (! RecreateEmptyDirectory(sourceRoot) || ! RecreateEmptyDirectory(destinationRoot) ||
            ! WriteFileTextFsIo(localIo, missingSource, "seed-before-missing-source"))
        {
            Fail(L"Single Move missing-source receipt fixture could not seed its private source and destination roots.");
            return true;
        }
        std::error_code removeMissingError;
        const bool removedMissingSource = std::filesystem::remove(missingSource, removeMissingError);
        if (removeMissingError || ! removedMissingSource || std::filesystem::exists(missingSource, removeMissingError) || removeMissingError)
        {
            Fail(L"Single Move receipt fixture could not explicitly remove its seeded missing-source leaf.");
            return true;
        }

        FileOpsRecursiveProgressRecorder singleMoveCallback{};
        const ULONGLONG singleMoveStarted = GetTickCount64();
        const HRESULT singleMoveHr =
            state.fsLocal->MoveItem(missingSource.c_str(), missingDestination.c_str(), FILESYSTEM_FLAG_NONE, nullptr, &singleMoveCallback, nullptr);
        emitShape(L"FileOps.SelfTest.CopyRecursiveMatrixSingleMoveMissingReceipt",
                  L"shape=one-missing-leaf;no-operation-control",
                  elapsedUs(singleMoveStarted),
                  singleMoveCallback,
                  singleMoveHr);
        bool singleReceiptValid = false;
        {
            std::scoped_lock lock(singleMoveCallback.mutex);
            singleReceiptValid = singleMoveCallback.completedCount == 1u && singleMoveCallback.itemCompletionCounts[0] == 1u &&
                                 singleMoveCallback.itemMutationResults[0].has_value() &&
                                 (singleMoveCallback.itemCompletedStatuses[0] == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) ||
                                  singleMoveCallback.itemCompletedStatuses[0] == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)) &&
                                 singleMoveCallback.itemMutationResults[0]->outcomeKnown == TRUE &&
                                 singleMoveCallback.itemMutationResults[0]->mutationCommitted == FALSE &&
                                 singleMoveCallback.itemMutationResults[0]->originalStillPresent == TRUE &&
                                 singleMoveCallback.itemMutationResults[0]->ownedStageDisposition == FileSystemOwnedStageDisposition::NotApplicable;
            for (size_t index = 1u; index < singleMoveCallback.itemCompletionCounts.size(); ++index)
                singleReceiptValid = singleReceiptValid && singleMoveCallback.itemCompletionCounts[index] == 0u;
        }
        if ((singleMoveHr != HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) && singleMoveHr != HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)) || ! singleReceiptValid ||
            std::filesystem::exists(missingSource) || std::filesystem::exists(missingDestination))
        {
            Fail(std::format(L"Single Move missing-source receipt failed (hr=0x{:08X}, receipt={}, sourceExists={}, destinationExists={}).",
                             static_cast<unsigned long>(singleMoveHr),
                             singleReceiptValid,
                             std::filesystem::exists(missingSource),
                             std::filesystem::exists(missingDestination)));
            return true;
        }

        std::error_code cleanupError;
        std::filesystem::remove_all(root, cleanupError);
        if (cleanupError || std::filesystem::exists(root, cleanupError) || cleanupError)
        {
            Fail(L"Single Move missing-source fixture failed explicit cleanup of its private roots.");
            return true;
        }
        cleanupRoot.release();
    }

    std::error_code ec;
    std::wstring alternateVolumeSkipDetail;
    std::optional<std::filesystem::path> alternateVolumeRoot = TryCreateAlternateWritableVolumeSelfTestRoot(state.tempRoot, alternateVolumeSkipDetail);
    if (! alternateVolumeRoot.has_value())
    {
        Debug::Perf::Emit(L"FileOps.SelfTest.LocalProviderCrossVolumeMoveNoFallback", std::format(L"skip={}", alternateVolumeSkipDetail), 0, 0, 0, S_FALSE);
    }
    else
    {
        auto cleanupAlternateVolumeRoot = wil::scope_exit([&]() noexcept
        {
            std::error_code cleanupEc;
            const std::filesystem::path root = alternateVolumeRoot.value();
            std::filesystem::remove_all(root, cleanupEc);
            PruneEmptyAlternateVolumeSandboxParents(root);
        });

        const std::filesystem::path realMoveSrcRoot = state.tempRoot / L"copy-matrix-real-cross-volume-src";
        const std::filesystem::path realMovePayload = realMoveSrcRoot / L"payload";
        const std::filesystem::path realMoveHeavy   = realMovePayload / L"real-cross-volume-heavy";
        if (! RecreateEmptyDirectory(realMoveHeavy))
        {
            Fail(L"Copy recursive matrix failed to reset real cross-volume move source.");
            return true;
        }
        for (int i = 0; i < 3; ++i)
        {
            if (! WriteTestFile(realMoveHeavy / std::format(L"real_move_{:02}.bin", i), kLargeBytes))
            {
                Fail(L"Copy recursive matrix failed to seed real cross-volume move files.");
                return true;
            }
        }

        FileOpsRecursiveProgressRecorder realMoveCallback{};
        realMoveCallback.matchingNeedle = realMoveHeavy.wstring();
        startedTick                     = GetTickCount64();
        hr                              = state.fsLocal->MoveItem(
            realMovePayload.c_str(), (alternateVolumeRoot.value() / realMovePayload.filename()).c_str(), copyFlags, &options, &realMoveCallback, nullptr);
        emitShape(L"FileOps.SelfTest.LocalProviderCrossVolumeMoveNoFallback",
                  L"shape=provider-native-only;host-managed-required",
                  elapsedUs(startedTick),
                  realMoveCallback,
                  hr);
        if (hr != HRESULT_FROM_WIN32(ERROR_NOT_SAME_DEVICE))
        {
            Fail(std::format(L"Local provider cross-volume Move expected ERROR_NOT_SAME_DEVICE, got 0x{:08X}.", static_cast<unsigned long>(hr)));
            return true;
        }
        if (! std::filesystem::exists(realMovePayload, ec) || ec || CountFilesRecursive(realMovePayload) != 3u)
        {
            Fail(L"Local provider cross-volume Move did not retain the complete source tree.");
            return true;
        }
        ec.clear();
        if (std::filesystem::exists(alternateVolumeRoot.value() / realMovePayload.filename(), ec))
        {
            Fail(L"Local provider cross-volume Move published destination content through a forbidden fallback.");
            return true;
        }
    }

    const std::filesystem::path errorSrcRoot = state.tempRoot / L"copy-matrix-error-src";
    const std::filesystem::path errorDstRoot = state.tempRoot / L"copy-matrix-error-dst";
    const std::filesystem::path errorPayload = errorSrcRoot / L"payload";
    const std::filesystem::path lockedFile   = errorPayload / L"locked.bin";
    if (! RecreateEmptyDirectory(errorPayload) || ! RecreateEmptyDirectory(errorDstRoot))
    {
        Fail(L"Copy recursive matrix failed to reset continue-on-error directories.");
        return true;
    }
    if (! WriteTestFile(errorPayload / L"ok.bin", 4096) || ! WriteTestFile(lockedFile, 4096))
    {
        Fail(L"Copy recursive matrix failed to seed continue-on-error files.");
        return true;
    }

    wil::unique_handle lockedHandle(CreateFileW(lockedFile.c_str(), GENERIC_READ, 0, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
    if (! lockedHandle)
    {
        Fail(L"Copy recursive matrix failed to open locked source file.");
        return true;
    }

    FileOpsRecursiveProgressRecorder errorCallback{};
    const FileSystemFlags continueFlags = static_cast<FileSystemFlags>(copyFlags | FILESYSTEM_FLAG_CONTINUE_ON_ERROR);
    startedTick                         = GetTickCount64();
    hr = state.fsLocal->CopyItem(errorPayload.c_str(), (errorDstRoot / errorPayload.filename()).c_str(), continueFlags, &options, &errorCallback, nullptr);
    emitShape(L"FileOps.SelfTest.CopyRecursiveMatrixContinueOnError",
              L"shape=recursive-copy-continue-on-error-locked-file",
              elapsedUs(startedTick),
              errorCallback,
              hr);
    if (hr != HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY))
    {
        Fail(std::format(L"Copy recursive matrix continue-on-error expected ERROR_PARTIAL_COPY, got 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }
    if (! std::filesystem::exists(errorDstRoot / errorPayload.filename() / L"ok.bin", ec))
    {
        Fail(L"Copy recursive matrix continue-on-error did not copy the unlocked file.");
        return true;
    }

    const std::filesystem::path cancelSrcRoot = state.tempRoot / L"copy-matrix-cancel-src";
    const std::filesystem::path cancelDstRoot = state.tempRoot / L"copy-matrix-cancel-dst";
    const std::filesystem::path cancelPayload = cancelSrcRoot / L"payload";
    if (! RecreateEmptyDirectory(cancelPayload) || ! RecreateEmptyDirectory(cancelDstRoot))
    {
        Fail(L"Copy recursive matrix failed to reset cancellation directories.");
        return true;
    }
    for (int i = 0; i < 16; ++i)
    {
        if (! WriteTestFile(cancelPayload / std::format(L"cancel_{:02}.bin", i), kLargeBytes))
        {
            Fail(L"Copy recursive matrix failed to seed cancellation files.");
            return true;
        }
    }

    FileOpsRecursiveProgressRecorder cancelCallback{};
    // Cancel once a worker has written bytes, so the cancellation lands while workers are active (a
    // file's announcement at zero bytes, I35 R10.1, precedes its transfer).
    cancelCallback.cancelAfterTransferredProgress = true;
    startedTick                                   = GetTickCount64();
    hr = state.fsLocal->CopyItem(cancelPayload.c_str(), (cancelDstRoot / cancelPayload.filename()).c_str(), copyFlags, &options, &cancelCallback, nullptr);
    emitShape(L"FileOps.SelfTest.CopyRecursiveMatrixCancel", L"shape=recursive-copy-cancel-while-workers-active", elapsedUs(startedTick), cancelCallback, hr);
    if (hr != HRESULT_FROM_WIN32(ERROR_CANCELLED) && hr != E_ABORT)
    {
        Fail(std::format(L"Copy recursive matrix cancellation expected cancellation HRESULT, got 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }
    if (cancelCallback.progressCount == 0)
    {
        Fail(L"Copy recursive matrix cancellation did not observe any progress before cancellation.");
        return true;
    }

    NextStep(state, SelfTestState::Step::Phase7_CopyItemsSaturatedPoolProducersHelp);
    return false;
}
case SelfTestState::Step::Phase7_CopyItemsSaturatedPoolProducersHelp:
{
    // Each root of a bulk CopyItems walks on a shared scheduler worker, and the walk's producer waits there
    // for queue room. Three calls of eight folders start more root walks than the pool has workers (16 at
    // most), and just-in-time discovery keeps each walk's queue at its nested concurrency, so every worker
    // can end up a producer waiting for copies that no worker is left to run. Such a producer copies its
    // own walk's queued items; before that, the calls never returned.
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 180'000ull))
    {
        Fail(L"Phase7_CopyItemsSaturatedPoolProducersHelp timed out.");
        return true;
    }

    if (! SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":16,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve"})json"))
    {
        Fail(L"Saturated-pool bulk copy could not configure manual copy/move concurrency sixteen.");
        return true;
    }

    constexpr size_t kCallCount    = 3u;
    constexpr size_t kRootsPerCall = 8u;  // below the concurrency of 16, so each root walks with a nested concurrency of 9
    constexpr size_t kFilesPerRoot = 24u; // more than a just-in-time queue of 9 holds
    constexpr size_t kFileBytes    = 4096u;

    const std::filesystem::path srcRoot = state.tempRoot / L"copyitems-saturated-src";
    const std::filesystem::path dstRoot = state.tempRoot / L"copyitems-saturated-dst";
    if (! RecreateEmptyDirectory(srcRoot) || ! RecreateEmptyDirectory(dstRoot))
    {
        Fail(L"Saturated-pool bulk copy failed to reset its directories.");
        return true;
    }

    // The calls, their callbacks and their paths live on the heap: a call that does not return in time keeps
    // using them, so they are then left alive rather than freed under it.
    struct SaturatedCall final
    {
        FileOpsRecursiveProgressRecorder callback{};
        FileOpsRecorderOperationControl control{callback}; // just-in-time discovery
        FileSystemOptions options{};
        std::vector<std::wstring> sources;
        std::vector<const wchar_t*> sourcePtrs;
        IFileSystem* fileSystem    = nullptr;
        const wchar_t* destination = nullptr;
        FileSystemFlags flags      = FILESYSTEM_FLAG_NONE;
        HANDLE startGate           = nullptr;
        HRESULT hr                 = E_PENDING;
    };
    struct SaturatedRun final
    {
        wil::unique_event_nothrow startGate;
        std::wstring destination;
        std::array<SaturatedCall, kCallCount> calls{};
    };
    std::unique_ptr<SaturatedRun> run(new (std::nothrow) SaturatedRun{});
    if (! run || FAILED(run->startGate.create(wil::EventOptions::ManualReset)))
    {
        Fail(L"Saturated-pool bulk copy could not allocate its calls.");
        return true;
    }
    run->destination = dstRoot.native();
    for (size_t callIndex = 0u; callIndex < kCallCount; ++callIndex)
    {
        SaturatedCall& call           = run->calls[callIndex];
        call.options.sizeBytes        = sizeof(FileSystemOptions);
        call.options.operationControl = &call.control;
        call.fileSystem               = state.fsLocal.get();
        call.destination              = run->destination.c_str();
        call.flags     = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);
        call.startGate = run->startGate.get();
        for (size_t rootIndex = 0u; rootIndex < kRootsPerCall; ++rootIndex)
        {
            const std::filesystem::path root = srcRoot / std::format(L"call{}-root{}", callIndex, rootIndex);
            if (! RecreateEmptyDirectory(root))
            {
                Fail(L"Saturated-pool bulk copy failed to create a source folder.");
                return true;
            }
            for (size_t fileIndex = 0u; fileIndex < kFilesPerRoot; ++fileIndex)
            {
                if (! WriteTestFile(root / std::format(L"file{:02}.bin", fileIndex), kFileBytes))
                {
                    Fail(L"Saturated-pool bulk copy failed to seed its files.");
                    return true;
                }
            }
            call.sources.push_back(root.native());
        }
        for (const std::wstring& source : call.sources)
        {
            call.sourcePtrs.push_back(source.c_str());
        }
    }

    std::vector<PerfMetricSample> inlineStepSamples;
    static_cast<void>(TryReadPerfMetricSamples("FileOps.CopyRecursiveParallel.ProducerInlineSteps", inlineStepSamples));
    const size_t inlineStepBaseline = inlineStepSamples.size();

    // The calls start together behind one gate, so their roots take the workers before any copy step exists.
    std::array<wil::unique_handle, kCallCount> threads{};
    std::array<HANDLE, kCallCount> startedThreads{};
    DWORD startedCount = 0u;
    for (size_t callIndex = 0u; callIndex < kCallCount; ++callIndex)
    {
        threads[callIndex].reset(CreateThread(nullptr,
                                              0u,
                                              [](void* parameter) noexcept -> DWORD
        {
            auto* call = static_cast<SaturatedCall*>(parameter);
            static_cast<void>(WaitForSingleObject(call->startGate, INFINITE));
            call->hr = call->fileSystem->CopyItems(call->sourcePtrs.data(),
                                                   static_cast<unsigned long>(call->sourcePtrs.size()),
                                                   call->destination,
                                                   call->flags,
                                                   &call->options,
                                                   &call->callback,
                                                   nullptr);
            return 0u;
        },
                                              &run->calls[callIndex],
                                              0u,
                                              nullptr));
        if (! threads[callIndex])
        {
            break;
        }
        startedThreads[startedCount++] = threads[callIndex].get();
    }
    run->startGate.SetEvent();
    const ULONGLONG copyStartTick = GetTickCount64();
    const DWORD waitResult    = startedCount == 0u
                                    ? WAIT_OBJECT_0
                                    : WaitForMultipleObjects(startedCount, startedThreads.data(), TRUE, static_cast<DWORD>(SelfTest::ScaleTimeout(60'000u)));
    const uint64_t durationUs = (GetTickCount64() - copyStartTick) * 1000ull;
    if (waitResult >= WAIT_OBJECT_0 + startedCount)
    {
        // A call that can still see a cancel ends; one that cannot keeps the run alive.
        for (SaturatedCall& call : run->calls)
        {
            std::scoped_lock lock(call.callback.mutex);
            call.callback.cancelRequested = true;
        }
        static_cast<void>(run.release());
        Fail(L"Saturated-pool bulk copy: the bulk CopyItems calls did not return within 60 seconds (every scheduler worker waits as a producer).");
        return true;
    }
    if (startedCount != kCallCount)
    {
        Fail(L"Saturated-pool bulk copy could not start its calls.");
        return true;
    }

    for (size_t callIndex = 0u; callIndex < kCallCount; ++callIndex)
    {
        SaturatedCall& call = run->calls[callIndex];
        if (call.hr != S_OK)
        {
            Fail(std::format(L"Saturated-pool bulk copy call {} failed: 0x{:08X}.", callIndex, static_cast<unsigned long>(call.hr)));
            return true;
        }
        std::scoped_lock lock(call.callback.mutex);
        if (call.callback.completedCount != kRootsPerCall)
        {
            Fail(std::format(L"Saturated-pool bulk copy call {} expected {} completions, got {}.", callIndex, kRootsPerCall, call.callback.completedCount));
            return true;
        }
        for (size_t rootIndex = 0u; rootIndex < kRootsPerCall; ++rootIndex)
        {
            if (call.callback.itemCompletionCounts[rootIndex] != 1u || call.callback.itemCompletedStatuses[rootIndex] != S_OK)
            {
                Fail(std::format(L"Saturated-pool bulk copy call {} root {} completed {} time(s) with 0x{:08X}.",
                                 callIndex,
                                 rootIndex,
                                 call.callback.itemCompletionCounts[rootIndex],
                                 static_cast<unsigned long>(call.callback.itemCompletedStatuses[rootIndex])));
                return true;
            }
            const std::filesystem::path copiedRoot = dstRoot / std::format(L"call{}-root{}", callIndex, rootIndex);
            if (CountFiles(copiedRoot) != kFilesPerRoot)
            {
                Fail(std::format(L"Saturated-pool bulk copy: {} holds {} files, expected {}.", copiedRoot.wstring(), CountFiles(copiedRoot), kFilesPerRoot));
                return true;
            }
        }
    }

    // Every root walk reports how many items its producer copied itself; with more walks than workers, some
    // producer finds none of its walk's items in flight. Without one, the case never reached the state the
    // fix is for and proves nothing.
    if (! TryReadPerfMetricSamples("FileOps.CopyRecursiveParallel.ProducerInlineSteps", inlineStepSamples) ||
        inlineStepSamples.size() < inlineStepBaseline + kCallCount * kRootsPerCall)
    {
        Fail(std::format(L"Saturated-pool bulk copy expected {} new FileOps.CopyRecursiveParallel.ProducerInlineSteps samples, baseline={}, total={}.",
                         kCallCount * kRootsPerCall,
                         inlineStepBaseline,
                         inlineStepSamples.size()));
        return true;
    }
    uint64_t helpingWalks        = 0u;
    uint64_t producerInlineSteps = 0u;
    for (size_t index = inlineStepBaseline; index < inlineStepSamples.size(); ++index)
    {
        if (inlineStepSamples[index].value0 > 0u)
        {
            ++helpingWalks;
            producerInlineSteps += inlineStepSamples[index].value0;
        }
    }
    if (helpingWalks == 0u)
    {
        Fail(L"Saturated-pool bulk copy: no root walk's producer copied an item itself, so no walk was ever left unserved.");
        return true;
    }
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemsSaturatedPoolProducersHelp",
                      std::format(L"calls={} rootsPerCall={} filesPerRoot={}", kCallCount, kRootsPerCall, kFilesPerRoot),
                      durationUs,
                      helpingWalks,
                      producerInlineSteps,
                      S_OK);

    NextStep(state, SelfTestState::Step::Phase7_CopyItemWaitingProducerSeesCancel);
    return false;
}
case SelfTestState::Step::Phase7_CopyItemWaitingProducerSeesCancel:
{
    // A walk's producer that waits for queue room asks the caller for a cancel itself. The first file
    // progress report of this copy is held, and its other queued items wait behind it on the provider's
    // callback lock, so none of them can see the cancel; the producer on the calling thread is the only part
    // of the walk left to ask. Before, it waited without asking, and a cancel reached the walk only once a
    // held item went on.
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(L"Phase7_CopyItemWaitingProducerSeesCancel timed out.");
        return true;
    }

    if (! SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve"})json"))
    {
        Fail(L"Waiting-producer cancel check could not configure manual copy/move concurrency four.");
        return true;
    }

    constexpr size_t kFileCount         = 24u; // more than the walk's just-in-time queue of 4
    constexpr size_t kFileBytes         = 64u * 1024u;
    const std::filesystem::path srcRoot = state.tempRoot / L"copyitem-waiting-producer-src";
    const std::filesystem::path dstRoot = state.tempRoot / L"copyitem-waiting-producer-dst";
    const std::filesystem::path payload = srcRoot / L"payload";
    if (! RecreateEmptyDirectory(payload) || ! RecreateEmptyDirectory(dstRoot))
    {
        Fail(L"Waiting-producer cancel check failed to reset its directories.");
        return true;
    }
    for (size_t fileIndex = 0u; fileIndex < kFileCount; ++fileIndex)
    {
        if (! WriteTestFile(payload / std::format(L"held{:02}.bin", fileIndex), kFileBytes))
        {
            Fail(L"Waiting-producer cancel check failed to seed its files.");
            return true;
        }
    }

    // Holds the copy's file progress reports until released (the provider serializes them, so the first
    // held report holds the others back too).
    struct HeldItemsCallback final : IFileSystemCallback
    {
        wil::unique_event_nothrow held;
        wil::unique_event_nothrow release;

        HRESULT STDMETHODCALLTYPE FileSystemProgress(FileSystemOperation /*operationType*/,
                                                     unsigned long /*totalItems*/,
                                                     unsigned long /*completedItems*/,
                                                     uint64_t /*totalBytes*/,
                                                     uint64_t /*completedBytes*/,
                                                     const wchar_t* /*currentSourcePath*/,
                                                     const wchar_t* /*currentDestinationPath*/,
                                                     uint64_t currentItemTotalBytes,
                                                     uint64_t /*currentItemCompletedBytes*/,
                                                     FileSystemOptions* /*options*/,
                                                     uint64_t /*progressStreamId*/,
                                                     void* /*cookie*/) noexcept override
        {
            if (currentItemTotalBytes > 0u)
            {
                held.SetEvent();
                static_cast<void>(WaitForSingleObject(release.get(), INFINITE));
            }
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemItemCompleted(FileSystemOperation /*operationType*/,
                                                          unsigned long /*itemIndex*/,
                                                          const wchar_t* /*sourcePath*/,
                                                          const wchar_t* /*destinationPath*/,
                                                          HRESULT /*status*/,
                                                          const FileSystemItemMutationResult* /*mutationResult*/,
                                                          FileSystemOptions* /*options*/,
                                                          void* /*cookie*/) noexcept override
        {
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemShouldCancel(BOOL* cancel, void* /*cookie*/) noexcept override
        {
            if (! cancel)
            {
                return E_POINTER;
            }
            *cancel = FALSE; // the operation control answers
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemIssue(FileSystemOperation /*operationType*/,
                                                  const wchar_t* /*sourcePath*/,
                                                  const wchar_t* /*destinationPath*/,
                                                  HRESULT /*status*/,
                                                  FileSystemIssueAction* action,
                                                  IFileSystemBoundObject** expectedDestination,
                                                  FileSystemOptions* /*options*/,
                                                  void* /*cookie*/) noexcept override
        {
            if (! action || ! expectedDestination)
            {
                return E_POINTER;
            }
            *expectedDestination = nullptr;
            *action              = FileSystemIssueAction::Cancel;
            return S_OK;
        }
    };
    // Just-in-time discovery (the queue holds the walk's concurrency); counts the cancel polls the producer
    // makes itself once the cancel is requested.
    struct WaitingProducerControl final : IFileSystemOperationControl
    {
        std::atomic<bool> cancel{false};
        std::atomic<DWORD> producerThreadId{0u};
        std::atomic<uint32_t> producerPollsAfterCancel{0u};

        HRESULT STDMETHODCALLTYPE FileSystemShouldAbort(BOOL* abort, void* /*cookie*/) noexcept override
        {
            if (! abort)
            {
                return E_POINTER;
            }
            const bool canceled = cancel.load(std::memory_order_acquire);
            if (canceled && GetCurrentThreadId() == producerThreadId.load(std::memory_order_acquire))
            {
                producerPollsAfterCancel.fetch_add(1u, std::memory_order_acq_rel);
            }
            *abort = canceled ? TRUE : FALSE;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemGetDiscoveryMode(FileSystemDiscoveryMode* mode, void* /*cookie*/) noexcept override
        {
            if (! mode)
            {
                return E_POINTER;
            }
            *mode = FILESYSTEM_DISCOVERY_JUST_IN_TIME;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE FileSystemReportDiscoveryProgress(const FileSystemDiscoveryProgress* progress, void* /*cookie*/) noexcept override
        {
            return progress != nullptr && progress->sizeBytes == sizeof(FileSystemDiscoveryProgress) ? S_OK : E_INVALIDARG;
        }
    };
    // The copy, its callback and its paths live on the heap: a copy that does not end in time keeps using
    // them, so they are then left alive rather than freed under it.
    struct WaitingProducerCopy final
    {
        HeldItemsCallback callback{};
        WaitingProducerControl control{};
        FileSystemOptions options{};
        std::wstring source;
        std::wstring destination;
        IFileSystem* fileSystem = nullptr;
        FileSystemFlags flags   = FILESYSTEM_FLAG_NONE;
        HRESULT hr              = E_PENDING;
    };
    std::unique_ptr<WaitingProducerCopy> copy(new (std::nothrow) WaitingProducerCopy{});
    if (! copy || FAILED(copy->callback.held.create(wil::EventOptions::ManualReset)) || FAILED(copy->callback.release.create(wil::EventOptions::ManualReset)))
    {
        Fail(L"Waiting-producer cancel check could not allocate its copy.");
        return true;
    }
    copy->options.sizeBytes        = sizeof(FileSystemOptions);
    copy->options.operationControl = &copy->control;
    copy->source                   = payload.native();
    copy->destination              = (dstRoot / payload.filename()).native();
    copy->fileSystem               = state.fsLocal.get();
    copy->flags                    = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);

    wil::unique_handle thread(CreateThread(nullptr,
                                           0u,
                                           [](void* parameter) noexcept -> DWORD
    {
        auto* job = static_cast<WaitingProducerCopy*>(parameter);
        job->control.producerThreadId.store(GetCurrentThreadId(), std::memory_order_release);
        job->hr = job->fileSystem->CopyItem(job->source.c_str(), job->destination.c_str(), job->flags, &job->options, &job->callback, nullptr);
        return 0u;
    },
                                           copy.get(),
                                           0u,
                                           nullptr));
    if (! thread)
    {
        Fail(L"Waiting-producer cancel check could not start its copy thread.");
        return true;
    }
    const auto abandon = [&](std::wstring_view failure) noexcept
    {
        // Release the held items first: the copy then ends on its own; one that does not keeps the job alive.
        copy->control.cancel.store(true, std::memory_order_release);
        copy->callback.release.SetEvent();
        if (WaitForSingleObject(thread.get(), static_cast<DWORD>(SelfTest::ScaleTimeout(30'000u))) != WAIT_OBJECT_0)
        {
            static_cast<void>(copy.release());
        }
        Fail(std::wstring(failure));
    };

    if (WaitForSingleObject(copy->callback.held.get(), static_cast<DWORD>(SelfTest::ScaleTimeout(30'000u))) != WAIT_OBJECT_0)
    {
        abandon(L"Waiting-producer cancel check: no queued item reported progress within 30 seconds.");
        return true;
    }
    // Every item the walk may queue (its just-in-time target of 4) is held, so the producer, listing the
    // fifth entry, now waits for room that cannot come.
    Sleep(500u);
    copy->control.cancel.store(true, std::memory_order_release);
    const ULONGLONG cancelTick = GetTickCount64();
    while (copy->control.producerPollsAfterCancel.load(std::memory_order_acquire) == 0u && GetTickCount64() - cancelTick < SelfTest::ScaleTimeout(5'000u))
    {
        Sleep(20u);
    }
    const uint32_t producerPolls = copy->control.producerPollsAfterCancel.load(std::memory_order_acquire);
    const uint64_t pollLatencyMs = GetTickCount64() - cancelTick;

    copy->callback.release.SetEvent();
    if (WaitForSingleObject(thread.get(), static_cast<DWORD>(SelfTest::ScaleTimeout(30'000u))) != WAIT_OBJECT_0)
    {
        static_cast<void>(copy.release()); // still in use by the copy
        Fail(L"Waiting-producer cancel check: the canceled copy did not end within 30 seconds of releasing its items.");
        return true;
    }
    if (producerPolls == 0u)
    {
        Fail(L"Waiting-producer cancel check: the producer waiting for queue room never asked the caller for the cancel.");
        return true;
    }
    if (copy->hr != HRESULT_FROM_WIN32(ERROR_CANCELLED) && copy->hr != E_ABORT)
    {
        Fail(std::format(L"Waiting-producer cancel check expected a cancellation HRESULT, got 0x{:08X}.", static_cast<unsigned long>(copy->hr)));
        return true;
    }
    const size_t copiedFiles = CountFiles(dstRoot / payload.filename());
    if (copiedFiles >= kFileCount)
    {
        Fail(std::format(L"Waiting-producer cancel check: the canceled copy still copied all {} files.", copiedFiles));
        return true;
    }
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemWaitingProducerSeesCancel",
                      std::format(L"files={} copied={}", kFileCount, copiedFiles),
                      pollLatencyMs * 1000ull,
                      producerPolls,
                      copiedFiles,
                      copy->hr);

    NextStep(state, SelfTestState::Step::Phase7_CopyItemWalkAtLimitParks);
    return false;
}
case SelfTestState::Step::Phase7_CopyItemWalkAtLimitParks:
{
    // While a walk's listing runs ahead it runs one item fewer than its concurrency, and a scheduler step that
    // finds the walk at that limit runs nothing. The scheduler then parks the walk until something it waits for
    // changes (an item queued or finished, the listing's end); before, it dispatched the walk again at once,
    // tens of thousands of times a second. A throttled folder whose subfolder, listed last, is held until the
    // files ahead of it are queued keeps the walk at its limit for most of the copy.
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(L"Phase7_CopyItemWalkAtLimitParks timed out.");
        return true;
    }

    if (! SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve"})json"))
    {
        Fail(L"Walk-at-limit check could not configure manual copy/move concurrency four.");
        return true;
    }

    constexpr size_t kFileCount       = 300u; // well past the walk's queue of 128, so the subfolder waits
    constexpr size_t kHeldFolderFiles = 4u;
    constexpr size_t kFileBytes       = 16u * 1024u;
    constexpr size_t kItemCount       = kFileCount + kHeldFolderFiles;
    // Parked, a walk gets at most a dispatch or two per change it waits for (an item queued, an item finished).
    constexpr uint64_t kMaxAtLimitDispatches = 8u * kItemCount + 256u;
    const std::filesystem::path srcRoot      = state.tempRoot / L"copyitem-walk-at-limit-src";
    const std::filesystem::path dstRoot      = state.tempRoot / L"copyitem-walk-at-limit-dst";
    const std::filesystem::path payload      = srcRoot / L"payload";
    const std::filesystem::path heldFolder   = payload / L"zz-held"; // listed after every file
    if (! RecreateEmptyDirectory(payload) || ! RecreateEmptyDirectory(heldFolder) || ! RecreateEmptyDirectory(dstRoot))
    {
        Fail(L"Walk-at-limit check failed to reset its directories.");
        return true;
    }
    for (size_t fileIndex = 0u; fileIndex < kFileCount; ++fileIndex)
    {
        if (! WriteTestFile(payload / std::format(L"f{:03}.bin", fileIndex), kFileBytes))
        {
            Fail(L"Walk-at-limit check failed to seed its files.");
            return true;
        }
    }
    for (size_t fileIndex = 0u; fileIndex < kHeldFolderFiles; ++fileIndex)
    {
        if (! WriteTestFile(heldFolder / std::format(L"h{}.bin", fileIndex), kFileBytes))
        {
            Fail(L"Walk-at-limit check failed to seed its subfolder.");
            return true;
        }
    }

    std::vector<PerfMetricSample> idleSamples;
    static_cast<void>(TryReadPerfMetricSamples("FileOps.CopyRecursiveParallel.IdleDispatches", idleSamples));
    const size_t idleBaseline = idleSamples.size();

    // The copy runs on its own thread with a bounded wait: a walk that is never woken fails the case instead of
    // hanging the run. The job lives on the heap: a copy that does not end in time keeps using it.
    struct AtLimitCopy final
    {
        FileOpsRecursiveProgressRecorder callback{};
        FileSystemOptions options{};
        std::wstring source;
        std::wstring destination;
        IFileSystem* fileSystem = nullptr;
        HRESULT hr              = E_PENDING;
    };
    std::unique_ptr<AtLimitCopy> copy(new (std::nothrow) AtLimitCopy{});
    if (! copy)
    {
        Fail(L"Walk-at-limit check could not allocate its copy.");
        return true;
    }
    copy->options.sizeBytes                    = sizeof(FileSystemOptions);
    copy->options.bandwidthLimitBytesPerSecond = 2ull * 1024ull * 1024ull; // keeps items running while the listing waits
    copy->source                               = payload.native();
    copy->destination                          = (dstRoot / payload.filename()).native();
    copy->fileSystem                           = state.fsLocal.get();
    wil::unique_handle copyThread(CreateThread(nullptr,
                                               0u,
                                               [](void* parameter) noexcept -> DWORD
    {
        auto* job = static_cast<AtLimitCopy*>(parameter);
        job->hr   = job->fileSystem->CopyItem(
            job->source.c_str(), job->destination.c_str(), static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE), &job->options, &job->callback, nullptr);
        return 0u;
    },
                                               copy.get(),
                                               0u,
                                               nullptr));
    if (! copyThread)
    {
        Fail(L"Walk-at-limit check could not start its copy thread.");
        return true;
    }
    if (WaitForSingleObject(copyThread.get(), static_cast<DWORD>(SelfTest::ScaleTimeout(60'000u))) != WAIT_OBJECT_0)
    {
        static_cast<void>(copy.release()); // still in use by the copy
        Fail(L"Walk-at-limit check: the throttled copy did not end within 60 seconds (a parked walk was never woken).");
        return true;
    }
    const HRESULT hr = copy->hr;
    if (hr != S_OK)
    {
        Fail(std::format(L"Walk-at-limit check: the throttled copy failed: 0x{:08X}.", static_cast<unsigned long>(hr)));
        return true;
    }
    const size_t copiedFiles = CountFilesRecursive(dstRoot / payload.filename());
    if (copiedFiles != kItemCount)
    {
        Fail(std::format(L"Walk-at-limit check: {} files copied, expected {}.", copiedFiles, kItemCount));
        return true;
    }

    if (! TryReadPerfMetricSamples("FileOps.CopyRecursiveParallel.IdleDispatches", idleSamples) || idleSamples.size() != idleBaseline + 1u)
    {
        Fail(std::format(L"Walk-at-limit check expected one new FileOps.CopyRecursiveParallel.IdleDispatches sample, baseline={}, total={}.",
                         idleBaseline,
                         idleSamples.size()));
        return true;
    }
    const PerfMetricSample& walk = idleSamples.back();
    // At least one dispatch found the walk at its limit, or the case never reached the state it checks. Its
    // limit is 3 (concurrency 4 while its listing runs ahead), which a pool of fewer than four workers (one per
    // logical processor, up to 16) cannot reach.
    if (walk.value0 == 0u && std::thread::hardware_concurrency() >= 4u)
    {
        Fail(L"Walk-at-limit check: no dispatch found the walk at its active limit, so the case proves nothing.");
        return true;
    }
    if (walk.value0 > kMaxAtLimitDispatches)
    {
        Fail(std::format(L"Walk-at-limit check: {} dispatches found the walk at its limit in {} ms (at most {} expected): the scheduler dispatches a "
                         L"walk that has nothing to run again without a change it waits for.",
                         walk.value0,
                         walk.durationUs / 1000u,
                         kMaxAtLimitDispatches));
        return true;
    }
    Debug::Perf::Emit(L"FileOps.SelfTest.CopyItemWalkAtLimitParks",
                      std::format(L"files={} heldFolderFiles={} bound={}", kFileCount, kHeldFolderFiles, kMaxAtLimitDispatches),
                      walk.durationUs,
                      walk.value0,
                      walk.value1,
                      hr);

    NextStep(state, SelfTestState::Step::Phase7_DeleteItemsNestedRootsWake);
    return false;
}
case SelfTestState::Step::Phase7_DeleteItemsNestedRootsWake:
{
    // A parallel DeleteItems deletes selected folders only after the selected items below them. Include DIR-OLD
    // between DIR and DIR\X in lexical path order to guard the ancestry stack against sibling interleaving. When
    // two workers start on the one ready descendant, the job parks and the completed child wakes its parent.
    // Repeated, each call with a bounded wait.
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 180'000ull))
    {
        Fail(L"Phase7_DeleteItemsNestedRootsWake timed out.");
        return true;
    }

    if (! SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve"})json"))
    {
        Fail(L"Nested-roots delete check could not configure delete concurrency eight.");
        return true;
    }

    constexpr size_t kRounds         = 20u;
    const std::filesystem::path root = state.tempRoot / L"deleteitems-nested-roots";
    if (! RecreateEmptyDirectory(root))
    {
        Fail(L"Nested-roots delete check failed to reset its directory.");
        return true;
    }
    // The call, its paths and its callback live on the heap: a call that does not return in time keeps using
    // them.
    struct NestedDelete final
    {
        FileOpsRecursiveProgressRecorder callback{};
        FileSystemOptions options{};
        std::array<std::wstring, 4> paths;
        std::array<const wchar_t*, 4> pathPtrs{};
        IFileSystem* fileSystem = nullptr;
        HRESULT hr              = E_PENDING;
    };
    for (size_t round = 0u; round < kRounds; ++round)
    {
        const std::filesystem::path folder  = root / L"DIR";
        const std::filesystem::path sibling = root / L"DIR-OLD";
        const std::filesystem::path child   = folder / L"X";
        const std::filesystem::path leaf    = child / L"Y";
        if (! RecreateEmptyDirectory(root) || ! RecreateEmptyDirectory(leaf) || ! RecreateEmptyDirectory(sibling) || ! WriteTestFile(leaf / L"f.bin", 4096u) ||
            ! WriteTestFile(child / L"g.bin", 4096u) || ! WriteTestFile(folder / L"h.bin", 4096u) || ! WriteTestFile(sibling / L"s.bin", 4096u))
        {
            Fail(L"Nested-roots delete check failed to seed a round.");
            return true;
        }
        std::unique_ptr<NestedDelete> call(new (std::nothrow) NestedDelete{});
        if (! call)
        {
            Fail(L"Nested-roots delete check could not allocate its call.");
            return true;
        }
        call->options.sizeBytes = sizeof(FileSystemOptions);
        call->fileSystem        = state.fsLocal.get();
        // DIR-OLD is a selected sibling between DIR and DIR\X in flat lexical order. DIR waits for X,
        // X waits for Y, and DIR-OLD is independently ready.
        call->paths = {folder.native(), sibling.native(), child.native(), leaf.native()};
        for (size_t index = 0u; index < call->paths.size(); ++index)
        {
            call->pathPtrs[index] = call->paths[index].c_str();
        }
        wil::unique_handle thread(CreateThread(nullptr,
                                               0u,
                                               [](void* parameter) noexcept -> DWORD
        {
            auto* job = static_cast<NestedDelete*>(parameter);
            job->hr   = job->fileSystem->DeleteItems(job->pathPtrs.data(),
                                                     static_cast<unsigned long>(job->pathPtrs.size()),
                                                     static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE),
                                                     &job->options,
                                                     &job->callback,
                                                     nullptr);
            return 0u;
        },
                                               call.get(),
                                               0u,
                                               nullptr));
        if (! thread)
        {
            Fail(L"Nested-roots delete check could not start its delete thread.");
            return true;
        }
        if (WaitForSingleObject(thread.get(), static_cast<DWORD>(SelfTest::ScaleTimeout(15'000u))) != WAIT_OBJECT_0)
        {
            static_cast<void>(call.release()); // still in use by the call
            Fail(std::format(L"Nested-roots delete check: DeleteItems of a folder and two items below it did not return within 15 seconds in round {} "
                             L"(a parked delete job was never woken).",
                             round));
            return true;
        }
        if (call->hr != S_OK || GetFileAttributesW(folder.c_str()) != INVALID_FILE_ATTRIBUTES || GetFileAttributesW(sibling.c_str()) != INVALID_FILE_ATTRIBUTES)
        {
            Fail(std::format(L"Nested-roots delete check round {}: DeleteItems returned 0x{:08X} and the folder {}.",
                             round,
                             static_cast<unsigned long>(call->hr),
                             GetFileAttributesW(folder.c_str()) == INVALID_FILE_ATTRIBUTES && GetFileAttributesW(sibling.c_str()) == INVALID_FILE_ATTRIBUTES
                                 ? L"is gone"
                                 : L"is still there"));
            return true;
        }
        for (size_t index = 0u; index < call->paths.size(); ++index)
        {
            const auto completions = call->callback.itemCompletionCounts[index];
            const auto status      = call->callback.itemCompletedStatuses[index];
            if (completions != 1u || status != S_OK)
            {
                Fail(std::format(L"Nested-roots delete check round {} item {}: {} completion reports, status 0x{:08X}.",
                                 round,
                                 index,
                                 completions,
                                 static_cast<unsigned long>(status)));
                return true;
            }
        }
    }
    Debug::Perf::Emit(L"FileOps.SelfTest.DeleteItemsNestedRootsWake",
                      std::format(L"rounds={} roots=4 interleavedSibling=1", kRounds),
                      (GetTickCount64() - nowTick) * 1000u,
                      kRounds,
                      4u,
                      S_OK);

    NextStep(state, SelfTestState::Step::Phase7_SharedPerItemScheduler);
    return false;
}
case SelfTestState::Step::Phase7_SharedPerItemScheduler:
{
    const auto failPhase = [&](std::wstring_view message) noexcept
    {
        if (state.taskB.has_value() && state.fileOps)
        {
            if (auto* task = state.fileOps->FindTask(state.taskB.value()))
            {
                if (const auto gate = task->_debugPostBeginDiscoveryGate.load(std::memory_order_acquire))
                    gate->Release();
            }
        }
        Fail(message);
    };
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 240'000ull))
    {
        failPhase(L"Phase7_SharedPerItemScheduler timed out.");
        return true;
    }

    const std::filesystem::path srcDir = state.tempRoot / L"shared-sched-src";
    const std::filesystem::path dstA   = state.tempRoot / L"shared-sched-dst-a";
    const std::filesystem::path dstB   = state.tempRoot / L"shared-sched-dst-b";

    constexpr int kFileCount         = 12;
    constexpr size_t kFileBytes      = 2ull * 1024ull * 1024ull;
    constexpr uint64_t kInitialLimit = 1ull * 1024ull * 1024ull;

    const std::filesystem::path smallFolder = srcDir / L"a_folder";
    const std::filesystem::path slowFolder  = srcDir / L"z_slow_dir";

    const auto maybeLogProgress = [&]() noexcept
    {
        if (state.lastProgressLogTick != 0 && nowTick >= state.lastProgressLogTick && (nowTick - state.lastProgressLogTick) < 1000ull)
        {
            return;
        }
        state.lastProgressLogTick = nowTick;

        size_t selectionCount = 0;
        if (state.folderWindow)
        {
            if (FolderView* fv = TryGetFolderView(state.folderWindow, FolderWindow::Pane::Left))
            {
                selectionCount = fv->GetSelectedOrFocusedPathAttributes().size();
            }
        }

        const auto describeTask = [&](wchar_t name, const std::optional<std::uint64_t>& taskId) noexcept -> std::wstring
        {
            if (! taskId.has_value())
            {
                return std::format(L"{}:none", name);
            }

            const std::uint64_t id = taskId.value();

            using Task = FolderWindow::FileOperationState::Task;
            Task* task = state.fileOps ? state.fileOps->FindTask(id) : nullptr;
            if (task)
            {
                unsigned int maxConc           = 0;
                size_t inFlight                = 0;
                unsigned long completedItems   = 0;
                unsigned long completedFiles   = 0;
                unsigned long completedFolders = 0;
                {
                    std::scoped_lock lock(task->_progressMutex, task->_perItemInFlightCallsMutex);
                    maxConc          = task->_perItemMaxConcurrency;
                    inFlight         = task->_perItemInFlightCallCount;
                    completedItems   = task->_progressCompletedItems;
                    completedFiles   = task->_completedTopLevelFiles;
                    completedFolders = task->_completedTopLevelFolders;
                }

                const bool started          = task->HasStarted();
                const bool entered          = task->HasEnteredOperation();
                const bool waiting          = task->IsWaitingInQueue();
                const bool queuePaused      = task->IsQueuePaused();
                const bool paused           = task->IsPaused();
                const bool discoveryInProg  = task->_discoveryAheadActive.load(std::memory_order_acquire);
                const bool discoverySkipped = task->_discoverySkipped.load(std::memory_order_acquire);
                const bool discoveryDone    = task->_discoveryClosed.load(std::memory_order_acquire);

                return std::format(L"{}:{} started={} entered={} waiting={} qPaused={} paused={} discovery(inProg={} skipped={} done={}) maxConc={} "
                                   L"discoveryMaxQueueDepth={} inFlight={} completedItems={} files={} folders={}",
                                   name,
                                   id,
                                   started ? 1 : 0,
                                   entered ? 1 : 0,
                                   waiting ? 1 : 0,
                                   queuePaused ? 1 : 0,
                                   paused ? 1 : 0,
                                   discoveryInProg ? 1 : 0,
                                   discoverySkipped ? 1 : 0,
                                   discoveryDone ? 1 : 0,
                                   maxConc,
                                   task->_discoveryMaxQueueDepth.load(std::memory_order_acquire),
                                   inFlight,
                                   completedItems,
                                   completedFiles,
                                   completedFolders);
            }

            const auto it = state.completedTasks.find(id);
            if (it != state.completedTasks.end())
            {
                const CompletedTaskInfo& info = it->second;
                return std::format(L"{}:{} completed hr=0x{:08X} started={} discoverySkipped={} discoveryMaxQueueDepth={} items={} files={} folders={}",
                                   name,
                                   id,
                                   static_cast<unsigned long>(info.hr),
                                   info.started ? 1 : 0,
                                   info.discoverySkipped ? 1 : 0,
                                   info.discoveryMaxQueueDepth,
                                   info.progressCompletedItems,
                                   info.completedFiles,
                                   info.completedFolders);
            }

            return std::format(L"{}:{} missing", name, id);
        };

        AppendLog(std::format(L"Phase7_SharedPerItemScheduler dbg stepState={} selection={} {} {}",
                              state.stepState,
                              selectionCount,
                              describeTask(L'A', state.taskA),
                              describeTask(L'B', state.taskB)));
    };
    maybeLogProgress();

    if (state.stepState == 0)
    {
        state.fileOps->ApplyQueueMode(false);
        state.taskA.reset();
        state.taskB.reset();
        state.markerTick          = 0;
        state.baselineThreadCount = 0;
        state.lastProgressLogTick = 0;

        static_cast<void>(SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":8,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"directorySizeDelayMs":1})json"));

        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstA) || ! RecreateEmptyDirectory(dstB))
        {
            failPhase(L"Failed to reset shared scheduler directories.");
            return true;
        }

        if (! CreateDeleteTree(slowFolder, 6, 50, 1))
        {
            failPhase(L"Failed to create slow directory tree for shared scheduler test.");
            return true;
        }

        if (! RecreateEmptyDirectory(smallFolder))
        {
            failPhase(L"Failed to create small folder for shared scheduler test.");
            return true;
        }

        if (! WriteTestFile(smallFolder / L"inside.bin", 1024))
        {
            failPhase(L"Failed to write small folder test file.");
            return true;
        }

        for (int i = 0; i < kFileCount; ++i)
        {
            const std::filesystem::path file = srcDir / std::format(L"f_{:02}.bin", i);
            if (! WriteTestFile(file, kFileBytes))
            {
                failPhase(L"Failed to write shared scheduler test file.");
                return true;
            }
        }

        if (! state.folderWindow)
        {
            failPhase(L"Missing FolderWindow for shared scheduler test.");
            return true;
        }

        FolderView* folderView = TryGetFolderView(state.folderWindow, FolderWindow::Pane::Left);
        if (! folderView)
        {
            failPhase(L"Failed to locate left FolderView for shared scheduler test.");
            return true;
        }

        folderView->SetFolderPath(srcDir);

        state.stepState = 1;
        return false;
    }

    if (! state.folderWindow)
    {
        return false;
    }

    FolderView* folderView = TryGetFolderView(state.folderWindow, FolderWindow::Pane::Left);
    if (! folderView)
    {
        return false;
    }
    const auto applySelection = [&]() noexcept
    {
        folderView->SetSelectionByDisplayNamePredicate([&](std::wstring_view displayName) noexcept -> bool
        {
            if (displayName == L"a_folder" || displayName == L"z_slow_dir")
            {
                return true;
            }
            if (displayName.size() >= 6 && displayName.starts_with(L"f_") && displayName.ends_with(L".bin"))
            {
                return true;
            }
            return false;
        });
    };
    const size_t expectedSelectionCount = static_cast<size_t>(kFileCount + 2);

    if (state.stepState == 1)
    {
        applySelection();

        const std::vector<FolderView::PathAttributes> selected = folderView->GetSelectedOrFocusedPathAttributes();
        if (selected.size() != expectedSelectionCount)
        {
            return false;
        }

        std::vector<std::filesystem::path> sourcePaths;
        sourcePaths.reserve(selected.size());
        for (const auto& item : selected)
        {
            sourcePaths.push_back(item.path);
        }

        state.baselineThreadCount = 0;

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE |
                                                                   FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY | FILESYSTEM_FLAG_CONTINUE_ON_ERROR);

        state.taskA = StartFileOperationAndGetId(state.fileOps,
                                                 FILESYSTEM_COPY,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsLocal,
                                                 std::move(sourcePaths),
                                                 dstA,
                                                 flags,
                                                 false,
                                                 kInitialLimit,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            failPhase(L"Failed to start shared scheduler copy task A.");
            return true;
        }

        state.markerTick = 0;
        state.stepState  = 2;
        return false;
    }

    if (state.stepState == 6)
    {
        if (! state.taskA.has_value() || ! state.taskB.has_value())
        {
            return false;
        }

        const auto itA = state.completedTasks.find(state.taskA.value());
        const auto itB = state.completedTasks.find(state.taskB.value());
        if (itA == state.completedTasks.end() || itB == state.completedTasks.end())
        {
            return false;
        }

        if (! itA->second.discoverySkipped || ! itB->second.discoverySkipped)
        {
            failPhase(L"Expected shared scheduler tasks to have discovery-ahead skipped.");
            return true;
        }

        const auto hasCanceledItem = [](const CompletedTaskInfo& info) noexcept
        {
            return std::ranges::any_of(info.sourceItemResults, [](const auto& item) noexcept {
                return item.has_value() && item->completion == FileOperations::ItemCompletion::Canceled;
            });
        };
        const HRESULT partialHr = HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY);

        // This fixture waits for at least one completed item in both tasks before requesting
        // cancellation. The typed aggregate is therefore Partial, while the interrupted sources
        // remain explicitly Canceled; a task-wide ERROR_CANCELLED would hide prior publication.
        if (itA->second.hr != partialHr || itB->second.hr != partialHr || ! hasCanceledItem(itA->second) || ! hasCanceledItem(itB->second))
        {
            failPhase(std::format(L"Expected partial/canceled shared scheduler tasks. A=0x{:08X} B=0x{:08X} canceledA={} canceledB={}",
                                  static_cast<unsigned long>(itA->second.hr),
                                  static_cast<unsigned long>(itB->second.hr),
                                  hasCanceledItem(itA->second),
                                  hasCanceledItem(itB->second)));
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase7_ParallelDeleteKnobs);
        return false;
    }

    if (state.stepState == 4 || state.stepState == 5)
    {
        if (! state.taskA.has_value() || ! state.taskB.has_value())
            return false;
        auto* task = state.fileOps ? state.fileOps->FindTask(state.taskB.value()) : nullptr;
        if (! task)
        {
            if (state.completedTasks.contains(state.taskB.value()))
            {
                failPhase(L"Task B completed before its gated discovery and cancellation witnesses.");
                return true;
            }
            return false;
        }
        const auto gate = task->_debugPostBeginDiscoveryGate.load(std::memory_order_acquire);
        if (! gate)
        {
            failPhase(L"Task B lost its post-discovery gate.");
            return true;
        }
        if (gate->HasTimedOut())
        {
            gate->Release();
            failPhase(L"Task B post-discovery gate timed out.");
            return true;
        }
        if (state.stepState == 4)
        {
            if (! gate->HasEntered() || state.completedTasks.find(state.taskA.value()) == state.completedTasks.end())
                return false;
            task->SkipDiscovery();
            const bool skipped = task->_discoverySkipped.load(std::memory_order_acquire);
            AppendLog(std::format(
                L"Phase7 exclusive handoff: A={} completed, B={} entered post-discovery gate, skip={}", state.taskA.value(), state.taskB.value(), skipped));
            gate->Release();
            if (! skipped)
            {
                failPhase(L"Task B did not accept the discovery skip at its gated open checkpoint.");
                return true;
            }
            state.stepState = 5;
            return false;
        }
        unsigned int maxConcurrency = 0;
        size_t inFlight             = 0;
        unsigned long completed = 0, files = 0, folders = 0;
        {
            std::scoped_lock lock(task->_progressMutex, task->_perItemInFlightCallsMutex);
            maxConcurrency = task->_perItemMaxConcurrency;
            inFlight       = task->_perItemInFlightCallCount;
            completed      = task->_progressCompletedItems;
            files          = task->_completedTopLevelFiles;
            folders        = task->_completedTopLevelFolders;
        }
        if (maxConcurrency <= 1u || inFlight <= 1u || completed == 0)
            return false;
        if (static_cast<uint64_t>(files) + static_cast<uint64_t>(folders) != completed)
        {
            failPhase(L"Task B just-in-time discovery counts mismatch.");
            return true;
        }
        AppendLog(std::format(
            L"Phase7 exclusive handoff: B={} maxConcurrency={} inFlight={} completed={}", state.taskB.value(), maxConcurrency, inFlight, completed));
        task->RequestCancel();
        state.stepState = 6;
        return false;
    }
    if (! state.taskA.has_value())
    {
        return false;
    }

    using Task  = FolderWindow::FileOperationState::Task;
    Task* taskA = state.fileOps ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
    Task* taskB = state.taskB.has_value() && state.fileOps ? state.fileOps->FindTask(state.taskB.value()) : nullptr;
    if (! taskA)
    {
        if (state.completedTasks.contains(state.taskA.value()))
        {
            failPhase(L"Task A completed before the exclusive queue and cancellation witnesses.");
            return true;
        }
        return false;
    }

    if (taskA->_discoveryAheadActive.load(std::memory_order_acquire) && ! taskA->_discoverySkipped.load(std::memory_order_acquire))
    {
        taskA->SkipDiscovery();
    }
    if (taskB && taskB->_discoveryAheadActive.load(std::memory_order_acquire) && ! taskB->_discoverySkipped.load(std::memory_order_acquire))
    {
        taskB->SkipDiscovery();
    }

    if (state.stepState == 2)
    {
        if (state.markerTick == 0 && taskA->HasStarted())
        {
            state.markerTick = nowTick;
        }

        unsigned int maxConcA           = 0;
        size_t inFlightA                = 0;
        unsigned long completedItemsA   = 0;
        unsigned long completedFilesA   = 0;
        unsigned long completedFoldersA = 0;
        {
            std::scoped_lock lock(taskA->_progressMutex, taskA->_perItemInFlightCallsMutex);
            maxConcA          = taskA->_perItemMaxConcurrency;
            inFlightA         = taskA->_perItemInFlightCallCount;
            completedItemsA   = taskA->_progressCompletedItems;
            completedFilesA   = taskA->_completedTopLevelFiles;
            completedFoldersA = taskA->_completedTopLevelFolders;
        }

        if (maxConcA <= 1u)
        {
            return false;
        }

        if (inFlightA <= 1u)
        {
            if (state.markerTick != 0 && nowTick >= state.markerTick && (nowTick - state.markerTick) > 15'000ull)
            {
                failPhase(L"Expected >1 in-flight per-item calls for task A but did not observe them.");
                return true;
            }
            return false;
        }

        if (! state.taskB.has_value())
        {
            state.baselineThreadCount = GetProcessThreadCount();
            if (state.baselineThreadCount == 0)
            {
                failPhase(L"Failed to snapshot process thread count after starting task A.");
                return true;
            }

            applySelection();
            const std::vector<FolderView::PathAttributes> selected = folderView->GetSelectedOrFocusedPathAttributes();
            if (selected.size() != expectedSelectionCount)
            {
                return false;
            }

            std::vector<std::filesystem::path> sourcePaths;
            sourcePaths.reserve(selected.size());
            for (const auto& item : selected)
            {
                sourcePaths.push_back(item.path);
            }

            const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE |
                                                                       FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY | FILESYSTEM_FLAG_CONTINUE_ON_ERROR);

            // The worker's pre-consumption callback holds B until its post-discovery
            // checkpoint is attached. A may finish at any time after this sample.
            using GateTask  = FolderWindow::FileOperationState::Task;
            auto preGate    = std::make_shared<FolderWindowFileOperationsStateInternal::SelfTestPausePoint>();
            auto postGate   = std::make_shared<FolderWindowFileOperationsStateInternal::SelfTestPausePoint>();
            auto workerTask = std::make_shared<std::atomic<GateTask*>>(nullptr);
            preGate->Set(true);
            postGate->Set(true);
            const auto releasePreGate = wil::scope_exit([&]() noexcept { preGate->Release(); });
            state.taskB               = StartFileOperationAndGetId(state.fileOps,
                                                                   FILESYSTEM_COPY,
                                                                   FolderWindow::Pane::Left,
                                                                   FolderWindow::Pane::Right,
                                                                   state.fsLocal,
                                                                   std::move(sourcePaths),
                                                                   dstB,
                                                                   flags,
                                                                   false,
                                                                   kInitialLimit,
                                                                   FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                                   false,
                                                                   nullptr,
                                                                   {},
                                                                   std::nullopt,
                                                                   {},
                                                                   [preGate, workerTask]() noexcept -> HRESULT
            {
                preGate->PauseUntil(30'000u,
                                    [&]() noexcept
                {
                    const auto* task = workerTask->load(std::memory_order_acquire);
                    return task && task->CancelRequestedDurable();
                });
                return preGate->HasTimedOut() ? HRESULT_FROM_WIN32(ERROR_TIMEOUT) : S_OK;
            });
            if (! state.taskB.has_value())
            {
                preGate->Release();
                failPhase(L"Failed to start shared scheduler copy task B.");
                return true;
            }
            auto* queuedTask = state.fileOps ? state.fileOps->FindTask(state.taskB.value()) : nullptr;
            if (! queuedTask)
            {
                preGate->Release();
                failPhase(L"Failed to attach the shared scheduler checkpoint to task B.");
                return true;
            }
            workerTask->store(queuedTask, std::memory_order_release);
            queuedTask->_debugPostBeginDiscoveryGate.store(postGate, std::memory_order_release);

            state.markerTick = 0;
            state.stepState  = 3;
            return false;
        }
    }

    if (state.stepState == 3)
    {
        if (! taskB)
            return false;
        unsigned int maxConcurrency = 0;
        size_t inFlight             = 0;
        unsigned long completed = 0, files = 0, folders = 0;
        {
            std::scoped_lock lock(taskA->_progressMutex, taskA->_perItemInFlightCallsMutex);
            maxConcurrency = taskA->_perItemMaxConcurrency;
            inFlight       = taskA->_perItemInFlightCallCount;
            completed      = taskA->_progressCompletedItems;
            files          = taskA->_completedTopLevelFiles;
            folders        = taskA->_completedTopLevelFolders;
        }
        if (! taskB->_waitingForExclusiveTransfer.load(std::memory_order_acquire) || maxConcurrency <= 1u || inFlight <= 1u || completed == 0 ||
            ! taskA->_discoverySkipped.load(std::memory_order_acquire))
            return false;
        if (taskB->_enteredOperation.load(std::memory_order_acquire))
        {
            failPhase(L"Task B entered while task A held the exclusive transfer admission.");
            return true;
        }
        if (static_cast<uint64_t>(files) + static_cast<uint64_t>(folders) != completed)
        {
            failPhase(L"Task A just-in-time discovery counts mismatch.");
            return true;
        }
        const size_t threadsNow = GetProcessThreadCount();
        if (threadsNow == 0)
        {
            failPhase(L"Failed to read process thread count during shared scheduler test.");
            return true;
        }
        const size_t delta = threadsNow >= state.baselineThreadCount ? threadsNow - state.baselineThreadCount : 0;
        if (delta > FolderWindow::FileOperationState::Task::kMaxInFlightFiles)
        {
            failPhase(std::format(L"Shared scheduler thread delta too high: baseline={} now={} delta={}.", state.baselineThreadCount, threadsNow, delta));
            return true;
        }
        const auto gate = taskB->_debugPostBeginDiscoveryGate.load(std::memory_order_acquire);
        if (! gate)
        {
            failPhase(L"Task B lost its pre-armed post-discovery checkpoint.");
            return true;
        }
        AppendLog(std::format(L"Phase7 exclusive handoff: A={} maxConcurrency={} inFlight={} completed={}, B={} waiting exclusive",
                              state.taskA.value(),
                              maxConcurrency,
                              inFlight,
                              completed,
                              state.taskB.value()));
        taskA->RequestCancel();
        state.markerTick = 0;
        state.stepState  = 4;
        return false;
    }
    return false;
}
case SelfTestState::Step::Phase7_ParallelDeleteKnobs:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 240'000ull))
    {
        Fail(L"Phase7_ParallelDeleteKnobs timed out.");
        return true;
    }

    const std::array<unsigned, 2> concurrencies{1u, 8u};
    const std::filesystem::path delRoot = state.tempRoot / L"delete-knob-tree";

    if (state.stepState == 0)
    {
        state.deleteKnobIndex = 0;
        state.stepState       = 1;
    }

    if (state.stepState == 1)
    {
        if (state.deleteKnobIndex >= concurrencies.size())
        {
            NextStep(state, SelfTestState::Step::Phase7_RecycleBinBatchDelete);
            return false;
        }

        const unsigned conc      = concurrencies[state.deleteKnobIndex];
        const std::string config = std::format(
            R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":{},"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048}})json",
            conc);
        static_cast<void>(SetPluginConfiguration(state.infoLocal.get(), config));

        if (! CreateDeleteTree(delRoot, 6, 30, 16 * 1024))
        {
            Fail(L"Failed to create delete-knob-tree.");
            return true;
        }

        const FileSystemFlags flags =
            static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);
        state.taskA =
            StartFileOperationAndGetId(state.fileOps, FILESYSTEM_DELETE, FolderWindow::Pane::Left, std::nullopt, state.fsLocal, {delRoot}, {}, flags, false);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start delete task for knob test.");
            return true;
        }

        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        if (state.completedTasks.find(state.taskA.value()) == state.completedTasks.end())
        {
            return false;
        }

        if (std::filesystem::exists(delRoot))
        {
            Fail(L"delete-knob-tree still exists after delete task completed.");
            return true;
        }

        ++state.deleteKnobIndex;
        state.stepState = 1;
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase7_RecycleBinBatchDelete:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 240'000ull))
    {
        Fail(L"Phase7_RecycleBinBatchDelete timed out.");
        return true;
    }

    const std::filesystem::path batchRoot      = state.tempRoot / L"recyclebin-batch";
    constexpr int kBatchFileCount              = 384;
    constexpr size_t kBatchFileBytes           = 4096;
    constexpr unsigned int kBaselineBatchSize  = 1u;
    constexpr unsigned int kCandidateBatchSize = 500u;

    const auto applyRecycleBinBatchConfig = [&](unsigned int batchSize, std::wstring_view label) noexcept -> bool
    {
        const std::string config = std::format(
            R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":1,"recycleBinBatchSize":{},"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve","searchBackendPreference":"auto","searchMaxDirectoryWalkers":4}})json",
            batchSize);
        if (! SetPluginConfiguration(state.infoLocal.get(), config))
        {
            Fail(std::format(L"Failed to apply local plugin config for {}.", label));
            return false;
        }

        std::string currentConfig;
        if (! BackupPluginConfiguration(state.infoLocal.get(), currentConfig))
        {
            Fail(std::format(L"Failed to read local plugin config back for {}.", label));
            return false;
        }

        const std::string expectedToken = std::format("\"recycleBinBatchSize\":{}", batchSize);
        if (currentConfig.find(expectedToken) == std::string::npos)
        {
            Fail(std::format(L"Local plugin config did not persist recycleBinBatchSize={} for {}.", batchSize, label));
            return false;
        }

        return true;
    };

    const auto startRecycleBinDelete = [&](std::optional<std::uint64_t>& taskSlot, std::wstring_view label) noexcept -> bool
    {
        FILETIME fileTime{};
        GetSystemTimePreciseAsFileTime(&fileTime);
        ULARGE_INTEGER timestamp{};
        timestamp.LowPart                 = fileTime.dwLowDateTime;
        timestamp.HighPart                = fileTime.dwHighDateTime;
        const std::wstring uniqueFileStem = std::format(L"rsrb_{:016X}_{:08X}", timestamp.QuadPart, GetCurrentProcessId());

        std::vector<std::filesystem::path> sourcePaths;
        if (! CreateSiblingFiles(batchRoot, kBatchFileCount, kBatchFileBytes, sourcePaths, uniqueFileStem))
        {
            Fail(std::format(L"Failed to create sibling files for {}.", label));
            return false;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_USE_RECYCLE_BIN | FILESYSTEM_FLAG_CONTINUE_ON_ERROR);
        taskSlot                    = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_DELETE,
                                                                 FolderWindow::Pane::Left,
                                                                 std::nullopt,
                                                                 state.fsLocal,
                                                                 std::move(sourcePaths),
                                                                 {},
                                                                 flags,
                                                                 false,
                                                                 0u,
                                                                 FolderWindow::FileOperationState::ExecutionMode::BulkItems);
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"Failed to start recycle-bin delete task for {}.", label));
            return false;
        }

        auto* task = state.fileOps->FindTask(taskSlot.value());
        if (! task)
        {
            Fail(std::format(L"Recycle-bin delete task for {} was not discoverable immediately after start.", label));
            return false;
        }

        if ((task->_flags & FILESYSTEM_FLAG_USE_RECYCLE_BIN) == 0)
        {
            Fail(std::format(L"Recycle-bin delete task for {} did not carry the recycle-bin flag.", label));
            return false;
        }

        return true;
    };

    const auto finalizeRecycleBinDelete = [&](const std::optional<std::uint64_t>& taskSlot, uint64_t& durationOut, std::wstring_view label) noexcept -> int
    {
        if (! taskSlot.has_value())
        {
            Fail(std::format(L"Recycle-bin delete task for {} was never started.", label));
            return -1;
        }

        const auto completionIt = state.completedTasks.find(taskSlot.value());
        if (completionIt == state.completedTasks.end())
        {
            return 0;
        }

        const CompletedTaskInfo& completion = completionIt->second;
        if (FAILED(completion.hr))
        {
            Fail(std::format(L"Recycle-bin delete task for {} failed: hr=0x{:08X}.", label, static_cast<unsigned long>(completion.hr)));
            return -1;
        }

        if (! completion.started)
        {
            Fail(std::format(L"Recycle-bin delete task for {} never reported started.", label));
            return -1;
        }

        std::error_code ec;
        if (! std::filesystem::exists(batchRoot, ec))
        {
            Fail(std::format(L"Recycle-bin batch root folder disappeared during {}.", label));
            return -1;
        }

        ec.clear();
        if (! std::filesystem::is_empty(batchRoot, ec))
        {
            Fail(std::format(L"Recycle-bin batch root folder still contains entries after {} completed.", label));
            return -1;
        }

        if (completion.progressCompletedItems < static_cast<unsigned long>(kBatchFileCount))
        {
            Fail(std::format(
                L"Recycle-bin delete task for {} completed only {} items; expected at least {}.", label, completion.progressCompletedItems, kBatchFileCount));
            return -1;
        }

        durationOut = (state.recycleBinBatchRunStartTick != 0 && completion.completionTick >= state.recycleBinBatchRunStartTick)
                          ? static_cast<uint64_t>(completion.completionTick - state.recycleBinBatchRunStartTick) * 1000ull
                          : 0ull;
        if (durationOut == 0)
        {
            Fail(std::format(L"Recycle-bin delete task for {} captured zero duration.", label));
            return -1;
        }

        return 1;
    };

    if (state.stepState == 0)
    {
        state.taskA.reset();
        state.taskB.reset();
        state.recycleBinBatchRunStartTick = 0;
        state.recycleBinBatchBaselineUs   = 0;
        state.recycleBinBatchCandidateUs  = 0;

        RecycleBinBatchTestSnapshot resetSnapshot{};
        const HRESULT snapshotHr = ReadRecycleBinBatchTestSnapshot(state.fsLocal.get(), true, resetSnapshot);
        if (FAILED(snapshotHr))
        {
            Fail(std::format(L"Failed to reset the recycle-bin batch route snapshot: hr=0x{:08X}.", static_cast<unsigned long>(snapshotHr)));
            return true;
        }

        if (! applyRecycleBinBatchConfig(kBaselineBatchSize, L"recycle-bin baseline"))
        {
            return true;
        }

        if (! startRecycleBinDelete(state.taskA, L"recycle-bin baseline"))
        {
            return true;
        }

        state.recycleBinBatchRunStartTick = nowTick;
        state.stepState                   = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        const int baselineStatus = finalizeRecycleBinDelete(state.taskA, state.recycleBinBatchBaselineUs, L"recycle-bin baseline");
        if (baselineStatus < 0)
        {
            return true;
        }
        if (baselineStatus == 0)
        {
            return false;
        }
        // The baseline recycles one item per call through the single-item progress sink.
        if (const std::wstring purgeFailure = PurgeExpectedRecycledTestItems(kBatchFileCount); ! purgeFailure.empty())
        {
            Fail(std::format(L"Phase7_RecycleBinBatchDelete baseline: {}", purgeFailure));
            return true;
        }

        RecycleBinBatchTestSnapshot baselineSnapshot{};
        const HRESULT snapshotHr = ReadRecycleBinBatchTestSnapshot(state.fsLocal.get(), true, baselineSnapshot);
        if (FAILED(snapshotHr))
        {
            Fail(std::format(L"Failed to read the recycle-bin baseline route snapshot: hr=0x{:08X}.", static_cast<unsigned long>(snapshotHr)));
            return true;
        }
        if (baselineSnapshot.batchCalls != 0u || baselineSnapshot.requestedItems != 0u || baselineSnapshot.observedItems != 0u ||
            baselineSnapshot.failedItems != 0u || baselineSnapshot.fallbackCount != 0u || baselineSnapshot.maxBatchSize != 0u)
        {
            Fail(std::format(L"recycleBinBatchSize=1 must bypass the batch route, got calls={} requested={} observed={} failed={} fallback={} maxBatch={}.",
                             baselineSnapshot.batchCalls,
                             baselineSnapshot.requestedItems,
                             baselineSnapshot.observedItems,
                             baselineSnapshot.failedItems,
                             baselineSnapshot.fallbackCount,
                             baselineSnapshot.maxBatchSize));
            return true;
        }

        if (! applyRecycleBinBatchConfig(kCandidateBatchSize, L"recycle-bin candidate"))
        {
            return true;
        }

        if (! startRecycleBinDelete(state.taskB, L"recycle-bin candidate"))
        {
            return true;
        }

        state.recycleBinBatchRunStartTick = nowTick;
        state.stepState                   = 2;
        return false;
    }

    const int candidateStatus = finalizeRecycleBinDelete(state.taskB, state.recycleBinBatchCandidateUs, L"recycle-bin candidate");
    if (candidateStatus < 0)
    {
        return true;
    }
    if (candidateStatus == 0)
    {
        return false;
    }

    RecycleBinBatchTestSnapshot candidateSnapshot{};
    const HRESULT snapshotHr = ReadRecycleBinBatchTestSnapshot(state.fsLocal.get(), false, candidateSnapshot);
    if (FAILED(snapshotHr))
    {
        Fail(std::format(L"Failed to read the recycle-bin candidate route snapshot: hr=0x{:08X}.", static_cast<unsigned long>(snapshotHr)));
        return true;
    }
    if (candidateSnapshot.batchCalls != 1u || candidateSnapshot.requestedItems != kBatchFileCount || candidateSnapshot.observedItems != kBatchFileCount ||
        candidateSnapshot.failedItems != 0u || candidateSnapshot.fallbackCount != 0u || candidateSnapshot.maxBatchSize != kBatchFileCount)
    {
        Fail(std::format(L"Recycle-bin candidate route mismatch: calls={} requested={} observed={} failed={} fallback={} maxBatch={}; expected 1/{}/{}/0/0/{}.",
                         candidateSnapshot.batchCalls,
                         candidateSnapshot.requestedItems,
                         candidateSnapshot.observedItems,
                         candidateSnapshot.failedItems,
                         candidateSnapshot.fallbackCount,
                         candidateSnapshot.maxBatchSize,
                         kBatchFileCount,
                         kBatchFileCount,
                         kBatchFileCount));
        return true;
    }
    // The candidate recycles every item through the batch progress sink.
    if (const std::wstring purgeFailure = PurgeExpectedRecycledTestItems(kBatchFileCount); ! purgeFailure.empty())
    {
        Fail(std::format(L"Phase7_RecycleBinBatchDelete candidate: {}", purgeFailure));
        return true;
    }

    const std::wstring detail = std::format(L"fileCount={} fileBytes={} baselineBatchSize={} candidateBatchSize={} root={}",
                                            kBatchFileCount,
                                            kBatchFileBytes,
                                            kBaselineBatchSize,
                                            kCandidateBatchSize,
                                            batchRoot.wstring());
    Debug::Perf::Emit(L"FileOps.SelfTest.RecycleBinBatchBaseline", detail, state.recycleBinBatchBaselineUs, kBatchFileCount, kBaselineBatchSize, S_OK);
    Debug::Perf::Emit(L"FileOps.SelfTest.RecycleBinBatchCandidate", detail, state.recycleBinBatchCandidateUs, kBatchFileCount, kCandidateBatchSize, S_OK);

    const uint64_t improvementUs =
        (state.recycleBinBatchBaselineUs > state.recycleBinBatchCandidateUs) ? (state.recycleBinBatchBaselineUs - state.recycleBinBatchCandidateUs) : 0ull;
    Debug::Perf::Emit(
        L"FileOps.SelfTest.RecycleBinBatchImprovement", detail, improvementUs, state.recycleBinBatchBaselineUs, state.recycleBinBatchCandidateUs, S_OK);
    Debug::Perf::Emit(L"FileOps.SelfTest.RecycleBinBatchRoute", L"candidate", 0u, candidateSnapshot.batchCalls, candidateSnapshot.observedItems, S_OK);

    AppendLog(std::format(L"Phase7_RecycleBinBatchDelete baseline={}us candidate={}us batchSize1={} batchSize2={} routeCalls={} observed={}",
                          state.recycleBinBatchBaselineUs,
                          state.recycleBinBatchCandidateUs,
                          kBaselineBatchSize,
                          kCandidateBatchSize,
                          candidateSnapshot.batchCalls,
                          candidateSnapshot.observedItems));

    // IFileOperation recycle latency varies with Defender, Search indexing, and the Shell recycle-bin
    // broker even on the same machine. Preserve the measured comparison as advisory evidence; the
    // process-local route snapshot above is the deterministic correctness gate.
    constexpr uint64_t kAbsoluteNoiseAllowanceUs = 500'000ull;
    constexpr uint64_t kRelativeNoiseDivisor     = 10ull;
    const uint64_t regressionAllowanceUs         = (std::max)(kAbsoluteNoiseAllowanceUs, state.recycleBinBatchBaselineUs / kRelativeNoiseDivisor);
    if (state.recycleBinBatchCandidateUs > state.recycleBinBatchBaselineUs + regressionAllowanceUs)
    {
        const uint64_t regressionUs = state.recycleBinBatchCandidateUs - state.recycleBinBatchBaselineUs;
        Debug::Perf::Emit(L"FileOps.SelfTest.RecycleBinBatchTimingAdvisory",
                          detail,
                          regressionUs,
                          state.recycleBinBatchBaselineUs,
                          state.recycleBinBatchCandidateUs,
                          S_FALSE);
        AppendLog(std::format(L"Phase7_RecycleBinBatchDelete timing advisory: baseline={}us candidate={}us allowance={}us.",
                              state.recycleBinBatchBaselineUs,
                              state.recycleBinBatchCandidateUs,
                              regressionAllowanceUs));
    }

    NextStep(state, SelfTestState::Step::Phase7_RecycleBinBatchDeleteMultiBatch);
    return false;
}
case SelfTestState::Step::Phase7_RecycleBinBatchDeleteMultiBatch:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 240'000ull))
    {
        Fail(L"Phase7_RecycleBinBatchDeleteMultiBatch timed out.");
        return true;
    }

    const std::filesystem::path batchRoot       = state.tempRoot / L"recyclebin-batch-multibatch";
    constexpr int kBatchFileCount               = 768;
    constexpr size_t kBatchFileBytes            = 4096;
    constexpr unsigned int kConfiguredBatchSize = 256u;

    const auto applyRecycleBinBatchConfig = [&](unsigned int batchSize) noexcept -> bool
    {
        const std::string config = std::format(
            R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":1,"recycleBinBatchSize":{},"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve","searchBackendPreference":"auto","searchMaxDirectoryWalkers":4}})json",
            batchSize);
        if (! SetPluginConfiguration(state.infoLocal.get(), config))
        {
            Fail(L"Failed to apply local plugin config for recycle-bin multi-batch validation.");
            return false;
        }

        std::string currentConfig;
        if (! BackupPluginConfiguration(state.infoLocal.get(), currentConfig))
        {
            Fail(L"Failed to read local plugin config back for recycle-bin multi-batch validation.");
            return false;
        }

        const std::string expectedToken = std::format("\"recycleBinBatchSize\":{}", batchSize);
        if (currentConfig.find(expectedToken) == std::string::npos)
        {
            Fail(std::format(L"Local plugin config did not persist recycleBinBatchSize={} for recycle-bin multi-batch validation.", batchSize));
            return false;
        }

        return true;
    };

    if (state.stepState == 0)
    {
        if (! applyRecycleBinBatchConfig(kConfiguredBatchSize))
        {
            return true;
        }

        RecycleBinBatchTestSnapshot resetSnapshot{};
        const HRESULT snapshotHr = ReadRecycleBinBatchTestSnapshot(state.fsLocal.get(), true, resetSnapshot);
        if (FAILED(snapshotHr))
        {
            Fail(std::format(L"Failed to reset the recycle-bin multi-batch route snapshot: hr=0x{:08X}.", static_cast<unsigned long>(snapshotHr)));
            return true;
        }

        FILETIME fileTime{};
        GetSystemTimePreciseAsFileTime(&fileTime);
        ULARGE_INTEGER timestamp{};
        timestamp.LowPart                 = fileTime.dwLowDateTime;
        timestamp.HighPart                = fileTime.dwHighDateTime;
        const std::wstring uniqueFileStem = std::format(L"rsrb_{:016X}_{:08X}", timestamp.QuadPart, GetCurrentProcessId());

        std::vector<std::filesystem::path> sourcePaths;
        if (! CreateSiblingFiles(batchRoot, kBatchFileCount, kBatchFileBytes, sourcePaths, uniqueFileStem))
        {
            Fail(L"Failed to create sibling files for recycle-bin multi-batch delete validation.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_USE_RECYCLE_BIN | FILESYSTEM_FLAG_CONTINUE_ON_ERROR);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_DELETE,
                                                                 FolderWindow::Pane::Left,
                                                                 std::nullopt,
                                                                 state.fsLocal,
                                                                 std::move(sourcePaths),
                                                                 {},
                                                                 flags,
                                                                 false,
                                                                 0u,
                                                                 FolderWindow::FileOperationState::ExecutionMode::BulkItems);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start recycle-bin multi-batch delete task.");
            return true;
        }

        auto* task = state.fileOps->FindTask(state.taskA.value());
        if (! task)
        {
            Fail(L"Recycle-bin multi-batch delete task was not discoverable immediately after start.");
            return true;
        }

        if ((task->_flags & FILESYSTEM_FLAG_USE_RECYCLE_BIN) == 0)
        {
            Fail(L"Recycle-bin multi-batch delete task did not carry the recycle-bin flag.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    const auto completionIt = state.taskA.has_value() ? state.completedTasks.find(state.taskA.value()) : state.completedTasks.end();
    if (completionIt == state.completedTasks.end())
    {
        return false;
    }

    const CompletedTaskInfo& completion = completionIt->second;
    if (FAILED(completion.hr))
    {
        Fail(std::format(L"Recycle-bin multi-batch delete task failed: hr=0x{:08X}.", static_cast<unsigned long>(completion.hr)));
        return true;
    }

    if (! completion.started)
    {
        Fail(L"Recycle-bin multi-batch delete task never reported started.");
        return true;
    }

    std::error_code ec;
    if (! std::filesystem::exists(batchRoot, ec))
    {
        Fail(L"Recycle-bin multi-batch root folder disappeared; the test expects only the sibling files to be recycled.");
        return true;
    }

    ec.clear();
    if (! std::filesystem::is_empty(batchRoot, ec))
    {
        Fail(L"Recycle-bin multi-batch root folder still contains entries after the task completed.");
        return true;
    }

    if (completion.progressCompletedItems < static_cast<unsigned long>(kBatchFileCount))
    {
        Fail(std::format(
            L"Recycle-bin multi-batch delete task completed only {} items; expected at least {}.", completion.progressCompletedItems, kBatchFileCount));
        return true;
    }

    RecycleBinBatchTestSnapshot batchSnapshot{};
    const HRESULT snapshotHr = ReadRecycleBinBatchTestSnapshot(state.fsLocal.get(), false, batchSnapshot);
    if (FAILED(snapshotHr))
    {
        Fail(std::format(L"Failed to read the recycle-bin multi-batch route snapshot: hr=0x{:08X}.", static_cast<unsigned long>(snapshotHr)));
        return true;
    }
    constexpr uint64_t kExpectedBatchCalls = 3u;
    if (batchSnapshot.batchCalls != kExpectedBatchCalls || batchSnapshot.requestedItems != kBatchFileCount || batchSnapshot.observedItems != kBatchFileCount ||
        batchSnapshot.failedItems != 0u || batchSnapshot.fallbackCount != 0u || batchSnapshot.maxBatchSize != kConfiguredBatchSize)
    {
        Fail(std::format(
            L"Recycle-bin multi-batch route mismatch: calls={} requested={} observed={} failed={} fallback={} maxBatch={}; expected {}/{}/{}/0/0/{}.",
            batchSnapshot.batchCalls,
            batchSnapshot.requestedItems,
            batchSnapshot.observedItems,
            batchSnapshot.failedItems,
            batchSnapshot.fallbackCount,
            batchSnapshot.maxBatchSize,
            kExpectedBatchCalls,
            kBatchFileCount,
            kBatchFileCount,
            kConfiguredBatchSize));
        return true;
    }
    if (const std::wstring purgeFailure = PurgeExpectedRecycledTestItems(kBatchFileCount); ! purgeFailure.empty())
    {
        Fail(std::format(L"Phase7_RecycleBinBatchDeleteMultiBatch: {}", purgeFailure));
        return true;
    }

    const std::wstring detail =
        std::format(L"fileCount={} fileBytes={} configuredBatchSize={} root={}", kBatchFileCount, kBatchFileBytes, kConfiguredBatchSize, batchRoot.wstring());
    Debug::Perf::Emit(
        L"FileOps.SelfTest.RecycleBinBatchConfiguredSize", detail, kConfiguredBatchSize, kBatchFileCount, completion.progressCompletedItems, S_OK);
    Debug::Perf::Emit(L"FileOps.SelfTest.RecycleBinBatchRoute", L"multi-batch", 0u, batchSnapshot.batchCalls, batchSnapshot.observedItems, S_OK);

    if (! state.localConfigOriginal.empty() && ! SetPluginConfiguration(state.infoLocal.get(), state.localConfigOriginal))
    {
        Fail(L"Failed to restore local plugin config after recycle-bin multi-batch validation.");
        return true;
    }
    state.localConfigDirty = false;

    NextStep(state, SelfTestState::Step::Phase7_RecycleBinTestItemsPurged);
    return false;
}
case SelfTestState::Step::Phase7_RecycleBinTestItemsPurged:
{
    static bool inProgress = false;
    if (inProgress)
        return false;
    inProgress       = true;
    const auto reset = wil::scope_exit([]() noexcept { inProgress = false; });
    // Owner decision Q12: a recycled test item must leave the user's Recycle Bin when its case ends.
    // Keep the Local provider's file and directory controls, then exercise pane F8 with an ordinary
    // file and a read-only file, and a long-path refusal alongside a real short Recycle.
    const std::filesystem::path purgeRoot = state.tempRoot / L"recyclebin-purge";
    FILETIME fileTime{};
    GetSystemTimePreciseAsFileTime(&fileTime);
    ULARGE_INTEGER timestamp{};
    timestamp.LowPart                         = fileTime.dwLowDateTime;
    timestamp.HighPart                        = fileTime.dwHighDateTime;
    const std::wstring uniqueStem             = std::format(L"rspurge_{:016X}_{:08X}", timestamp.QuadPart, GetCurrentProcessId());
    const std::filesystem::path recycledFile  = purgeRoot / (uniqueStem + L".txt");
    const std::filesystem::path recycledTree  = purgeRoot / (uniqueStem + L"_tree");
    const std::filesystem::path decoyRecycled = purgeRoot / L"$Rdecoy.txt";

    if (const std::wstring earlierLeak = SelfTest::PurgeRecycledTestItems(); ! earlierLeak.empty())
    {
        Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: earlier items stayed in the Recycle Bin: {}", earlierLeak));
        return true;
    }
    if (! RecreateEmptyDirectory(purgeRoot) || ! SelfTest::WriteTextFile(recycledFile, "recycled test file") ||
        ! SelfTest::WriteTextFile(recycledTree / L"child.txt", "recycled test child") || ! SelfTest::WriteTextFile(decoyRecycled, "decoy"))
    {
        Fail(L"Phase7_RecycleBinTestItemsPurged: failed to create its fixtures.");
        return true;
    }

    // Taking the journal moves these records out of the phase-boundary purge, so purge them here on
    // every exit; a record already purged is a no-op.
    std::vector<SelfTest::RecycledTestItem> journal;
    const auto purgeTakenRecords = wil::scope_exit([&]() noexcept
    {
        for (const SelfTest::RecycledTestItem& record : journal)
        {
            if (std::wstring leak = SelfTest::PurgeRecycledTestItem(record); ! leak.empty())
            {
                AppendLog(std::format(L"Phase7_RecycleBinTestItemsPurged: {}", leak));
            }
        }
    });

    const HRESULT fileHr = state.fsLocal->DeleteItem(recycledFile.c_str(), FILESYSTEM_FLAG_USE_RECYCLE_BIN, nullptr, nullptr, nullptr);
    const HRESULT treeHr = state.fsLocal->DeleteItem(
        recycledTree.c_str(), static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_USE_RECYCLE_BIN), nullptr, nullptr, nullptr);
    const HRESULT takeHr = SelfTest::TakeRecycledTestItems(journal);
    if (fileHr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) && treeHr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) && journal.empty() &&
        GetFileAttributesW(recycledFile.c_str()) != INVALID_FILE_ATTRIBUTES &&
        GetFileAttributesW((recycledTree / L"child.txt").c_str()) != INVALID_FILE_ATTRIBUTES)
    {
        RecordCurrentPhase(state, SelfTest::SelfTestCaseResult::Status::skipped, L"The Shell refused both sandbox controls without recycling them.");
        NextStep(state, SelfTestState::Step::Phase8_DefaultBandwidthLimitFromSettings);
        return false;
    }
    if (FAILED(fileHr) || FAILED(treeHr) || takeHr != S_OK)
    {
        Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: Recycle or journal take failed (file=0x{:08X} tree=0x{:08X} take=0x{:08X}).",
                         static_cast<unsigned long>(fileHr),
                         static_cast<unsigned long>(treeHr),
                         static_cast<unsigned long>(takeHr)));
        return true;
    }

    const auto paneRoot                      = purgeRoot / L"pane";
    const auto ordinary                      = paneRoot / (uniqueStem + L"_ordinary.txt");
    const auto readOnly                      = paneRoot / (uniqueStem + L"_readonly.txt");
    constexpr std::string_view ordinaryBytes = "the ordinary F8 fixture";
    constexpr std::string_view readOnlyBytes = "the read-only F8 fixture";
    FILE_ID_INFO ordinaryId{};
    FILE_ID_INFO readOnlyId{};
    const auto readId = [](const std::filesystem::path& path, FILE_ID_INFO& id) noexcept
    {
        const auto extended = MakeExtendedPathForSelfTest(path);
        const wil::unique_hfile file(CreateFileW(extended.c_str(),
                                                 FILE_READ_ATTRIBUTES,
                                                 FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                 nullptr,
                                                 OPEN_EXISTING,
                                                 FILE_FLAG_OPEN_REPARSE_POINT,
                                                 nullptr));
        return file && GetFileInformationByHandleEx(file.get(), FileIdInfo, &id, sizeof(id));
    };
    if (! RecreateEmptyDirectory(paneRoot) || ! SelfTest::WriteTextFile(ordinary, ordinaryBytes) || ! SelfTest::WriteTextFile(readOnly, readOnlyBytes) ||
        ! SetFileAttributesW(readOnly.c_str(), FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_ARCHIVE) || ! readId(ordinary, ordinaryId) ||
        ! readId(readOnly, readOnlyId))
    {
        Fail(L"Phase7_RecycleBinTestItemsPurged: could not seed and identify the ordinary and read-only F8 fixtures.");
        return true;
    }

    const auto recycleThroughPane = [&]() noexcept -> bool
    {
        constexpr auto pane    = FolderWindow::Pane::Left;
        auto* const folder     = TryGetFolderWindow(state.mainWindow);
        auto* const operations = state.fileOps;
        RedSalamander::TestSupport::ScopedWindowActivationBlocker activationBlocker;
        if (! folder || ! operations || operations->HasActiveOperations() || folder->GetFileSystemPluginId(pane) != kPluginIdLocal ||
            (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! activationBlocker.Start()))
            return false;
        const auto provider = folder->GetFileSystem(pane);
        for (const auto* path : {&ordinary, &readOnly})
        {
            const auto route = FileSystemRouteContract::Query(provider.get(), path->native(), FILESYSTEM_DELETE, kPluginIdLocal);
            if (route.state != FileSystemRouteContract::QueryState::Available || ! route.snapshot.recycleOperation)
                return false;
        }
        const HWND foreground             = GetForegroundWindow();
        const auto originalPath           = folder->GetCurrentPath(pane);
        const auto originalPane           = folder->GetActivePane();
        const auto originalConfirmations  = g_settings.confirmations;
        const auto originalAutoDismiss    = operations->GetAutoDismissSuccess();
        const auto originalAutoAccept     = HostGetAutoAcceptPrompts();
        const auto originalPromptOverride = HostGetTestPromptResultOverride();
        uint64_t taskId                   = 0u;
        const auto restorePane            = wil::scope_exit([&]() noexcept
        {
            const bool quiet = CancelOutstandingSelfTestOperations(operations);
            if (quiet && taskId != 0u)
            {
                operations->DismissCompletedTask(taskId);
                operations->DebugRemoveDiagnosticsForTask(taskId);
                state.completedTasks.erase(taskId);
            }
            if (! quiet)
                state.retainTempRootOnFailure = true;
            if (originalPath)
                folder->SetFolderPath(pane, *originalPath);
            folder->SetActivePane(originalPane);
            g_settings.confirmations = originalConfirmations;
            operations->SetAutoDismissSuccess(originalAutoDismiss);
            HostSetAutoAcceptPrompts(originalAutoAccept);
            HostSetTestPromptResultOverride(originalPromptOverride);
        });
        if (! g_settings.confirmations)
            g_settings.confirmations.emplace();
        g_settings.confirmations->confirmOn.deleteItems = false;
        operations->SetAutoDismissSuccess(false);
        HostSetAutoAcceptPrompts(false);
        HostSetTestPromptResultOverride(HOST_PROMPT_RESULT_CANCEL);
        folder->SetFolderPath(pane, paneRoot);
        folder->SetActivePane(pane);
        const auto listed = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            return CurrentPanePathEquals(folder, pane, paneRoot) && folder->DebugHasItemDisplayName(pane, ordinary.filename().native()) &&
                   folder->DebugHasItemDisplayName(pane, readOnly.filename().native());
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(8)), .operationName = L"real Recycle pane listing"});
        if (! listed.conditionMet)
            return false;
        const auto ordinaryName = ordinary.filename().native();
        const auto readOnlyName = readOnly.filename().native();
        folder->SetPaneSelectionByDisplayNamePredicate(
            pane, [&](std::wstring_view name) noexcept { return name == ordinaryName || name == readOnlyName; }, true);
        const auto targets = folder->DebugGetPaneCommandTargetPathsForSelfTest(pane);
        if (folder->GetActivePane() != pane || ! CurrentPanePathEquals(folder, pane, paneRoot) ||
            ! std::ranges::is_permutation(targets, std::array{ordinary, readOnly}))
            return false;
        const uint64_t promptsBefore = HostGetTestPromptRequestCount();
        std::vector<FolderWindow::FileOperationState::Task*> active;
        operations->CollectTasks(active);
        std::vector<uint64_t> previousTasks;
        std::ranges::transform(active, std::back_inserter(previousTasks), [](const auto* task) noexcept { return task->GetId(); });
        SendMessageW(state.mainWindow, WM_COMMAND, MAKEWPARAM(IDM_PANE_DELETE, 0), 0);
        operations->CollectTasks(active);
        std::erase_if(active, [&](const auto* task) noexcept { return std::ranges::find(previousTasks, task->GetId()) != previousTasks.end(); });
        if (active.size() != 1u || active.front()->GetOperation() != FILESYSTEM_DELETE)
            return false;
        taskId                = active.front()->GetId();
        bool unexpectedPrompt = false;
        const auto done       = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            if (auto* const task = operations->FindTask(taskId); TryGetConflictPromptCopy(task))
            {
                unexpectedPrompt = true;
                task->RequestCancel();
            }
            return state.completedTasks.contains(taskId) && ! operations->HasActiveOperations();
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(20)), .operationName = L"real ordinary and read-only F8 Recycle"});
        if (! done.conditionMet || unexpectedPrompt || HostGetTestPromptRequestCount() != promptsBefore || GetForegroundWindow() != foreground)
            return false;
        const auto& completion = state.completedTasks.at(taskId);
        return completion.hr == S_OK && completion.conflictPromptCount == 0u && completion.sourceItemResults.size() == 2u &&
               std::ranges::all_of(completion.sourceItemResults,
                                   [](const auto& item) noexcept
        {
            return item && item->status == S_OK && item->completion == FileOperations::ItemCompletion::Completed &&
                   item->sourceDisposition == FileOperations::SourceDisposition::Removed;
        });
    };
    const bool paneRecycled = recycleThroughPane();
    std::vector<SelfTest::RecycledTestItem> paneJournal;
    const HRESULT paneTakeHr = SelfTest::TakeRecycledTestItems(paneJournal);
    std::ranges::move(paneJournal, std::back_inserter(journal));
    if (! paneRecycled || FAILED(paneTakeHr) || paneJournal.size() != 2u)
    {
        Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: real pane F8 did not recycle both files without a prompt (completed={} journal={} hr=0x{:08X}).",
                         paneRecycled,
                         paneJournal.size(),
                         static_cast<unsigned long>(paneTakeHr)));
        return true;
    }

    const auto refusalRoot                = purgeRoot / L"long-refusal";
    const auto shortSibling               = refusalRoot / L"short.txt";
    constexpr size_t longPathLength       = MAX_PATH + 12u;
    const size_t prefixLength             = refusalRoot.native().size() + 1u;
    constexpr std::wstring_view extension = L".txt";
    if (shortSibling.native().size() >= MAX_PATH || prefixLength + extension.size() >= longPathLength || longPathLength - prefixLength > 255u)
    {
        Fail(L"Phase7_RecycleBinTestItemsPurged: the fixture must admit one short and one long path with valid leaf lengths.");
        return true;
    }
    const auto longFile                   = refusalRoot / (std::wstring(longPathLength - prefixLength - extension.size(), L'x') + std::wstring(extension));
    constexpr std::string_view longBytes  = "the long fixture must stay";
    constexpr std::string_view shortBytes = "the short fixture must recycle";
    FILE_ID_INFO longId{};
    FILE_ID_INFO shortId{};
    if (longFile.native().size() <= MAX_PATH || ! RecreateEmptyDirectory(refusalRoot) || ! SelfTest::WriteTextFile(longFile, longBytes) ||
        ! SelfTest::WriteTextFile(shortSibling, shortBytes) || ! readId(longFile, longId) || ! readId(shortSibling, shortId))
    {
        Fail(L"Phase7_RecycleBinTestItemsPurged: could not seed and identify the owned long-path and short-sibling fixtures.");
        return true;
    }

    const auto longSourceUnchanged = [&]() noexcept
    {
        // The outstanding question holds DELETE on the original. Share that access and
        // compare both the identity and the exact payload on one no-follow handle.
        const auto extended = MakeExtendedPathForSelfTest(longFile);
        const wil::unique_hfile original(CreateFileW(extended.c_str(),
                                                     FILE_READ_ATTRIBUTES | FILE_READ_DATA,
                                                     FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                     nullptr,
                                                     OPEN_EXISTING,
                                                     FILE_FLAG_OPEN_REPARSE_POINT,
                                                     nullptr));
        FILE_ID_INFO currentId{};
        std::array<char, longBytes.size() + 1u> bytes{};
        DWORD bytesRead = 0u;
        if (! original || ! GetFileInformationByHandleEx(original.get(), FileIdInfo, &currentId, sizeof(currentId)) ||
            ! ReadFile(original.get(), bytes.data(), static_cast<DWORD>(bytes.size()), &bytesRead, nullptr))
        {
            AppendLog(std::format(L"Long Recycle original check could not read the file (error {}).", GetLastError()));
            return false;
        }
        return currentId.VolumeSerialNumber == longId.VolumeSerialNumber && std::ranges::equal(currentId.FileId.Identifier, longId.FileId.Identifier) &&
               std::string_view(bytes.data(), bytesRead) == longBytes;
    };
    const auto skipRecycleRefusal =
        [&](const std::filesystem::path& refusedPath, const std::filesystem::path& sibling, HRESULT expectedStatus, const auto& sourceUnchanged) -> bool
    {
        using Task             = FolderWindow::FileOperationState::Task;
        using Action           = Task::ConflictAction;
        auto* const operations = state.fileOps;
        RedSalamander::TestSupport::ScopedWindowActivationBlocker activationBlocker;
        if (! operations || operations->HasActiveOperations() ||
            (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! activationBlocker.Start()))
        {
            AppendLog(L"Recycle refusal fixture failed its idle-operation or activation precondition.");
            return false;
        }
        const auto foreground          = GetForegroundWindow();
        const bool originalAutoDismiss = operations->GetAutoDismissSuccess();
        operations->SetAutoDismissSuccess(false);
        uint64_t taskId     = 0u;
        const auto restore  = wil::scope_exit([&]() noexcept
        {
            if (CancelOutstandingSelfTestOperations(operations))
            {
                if (taskId != 0u)
                {
                    operations->DismissCompletedTask(taskId);
                    operations->DebugRemoveDiagnosticsForTask(taskId);
                    state.completedTasks.erase(taskId);
                }
            }
            else
                state.retainTempRootOnFailure = true;
            operations->SetAutoDismissSuccess(originalAutoDismiss);
        });
        const auto admitted = StartFileOperationAndGetId(operations,
                                                         FILESYSTEM_DELETE,
                                                         FolderWindow::Pane::Left,
                                                         std::nullopt,
                                                         state.fsLocal,
                                                         {refusedPath, sibling},
                                                         {},
                                                         FILESYSTEM_FLAG_USE_RECYCLE_BIN,
                                                         false,
                                                         0u,
                                                         FolderWindow::FileOperationState::ExecutionMode::BulkItems);
        if (! admitted.has_value())
        {
            AppendLog(L"Recycle refusal task admission failed.");
            return false;
        }
        taskId                 = admitted.value();
        uint64_t generation    = 0u;
        unsigned int questions = 0u;
        bool answeredSkip      = false;
        const auto done        = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* const task = operations->FindTask(taskId);
            if (const auto prompt = TryGetConflictPromptCopy(task); prompt && prompt->buttonsPublishable && prompt->generation != generation)
            {
                generation = prompt->generation;
                ++questions;
                const bool originalIntact           = sourceUnchanged();
                const bool taskScopedDelete         = PromptHasAction(*prompt, Action::PermanentDeleteAll);
                const bool expectedTaskScopedDelete = expectedStatus == COPYENGINE_E_RECYCLE_SIZE_TOO_BIG;
                const bool expected = questions == 1u && prompt->deferredConsent && prompt->sourcePath == refusedPath.native() && prompt->sourceIdentity &&
                                      prompt->status == expectedStatus && prompt->bucket == Task::ConflictBucket::RecycleFailed && prompt->factItemCountKnown &&
                                      prompt->factItemCount == 1u && prompt->defaultAction == Action::Cancel && prompt->escapeAction == Action::Cancel &&
                                      ! prompt->applyToAllEligible && ! prompt->skipAllEligible && PromptHasAction(*prompt, Action::PermanentDelete) &&
                                      PromptHasAction(*prompt, Action::Skip) && PromptHasAction(*prompt, Action::Cancel) &&
                                      taskScopedDelete == expectedTaskScopedDelete && originalIntact;
                if (expected && task->SubmitConflictDecision(generation, Action::Skip, false))
                    answeredSkip = true;
                else
                {
                    AppendLog(std::format(L"Recycle refusal unexpected question or refused Skip: status=0x{:08X}, exactPath={}, identity={}, original={}, "
                                          L"deferred={}, countKnown={}, count={}, expectedPrompt={}.",
                                          static_cast<unsigned long>(prompt->status),
                                          prompt->sourcePath == refusedPath.native(),
                                          static_cast<bool>(prompt->sourceIdentity),
                                          originalIntact,
                                          prompt->deferredConsent,
                                          prompt->factItemCountKnown,
                                          prompt->factItemCount,
                                          expected));
                    task->RequestCancel();
                }
            }
            return state.completedTasks.contains(taskId) && ! operations->HasActiveOperations();
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(20)), .operationName = L"Recycle refusal and real short sibling"});
        const bool keptFocus   = GetForegroundWindow() == foreground;
        const bool intactAfter = sourceUnchanged();
        if (! done.conditionMet || ! answeredSkip || questions != 1u || ! keptFocus || ! intactAfter)
        {
            AppendLog(std::format(L"Recycle refusal completion: settled={}, answered={}, questions={}, focus={}, original={}.",
                                  done.conditionMet,
                                  answeredSkip,
                                  questions,
                                  keptFocus,
                                  intactAfter));
            return false;
        }
        const auto& completion = state.completedTasks.at(taskId);
        if (completion.hr != S_FALSE || completion.consentPromptCount != 1u || completion.conflictPromptCount != 0u ||
            completion.sourceItemResults.size() != 2u)
        {
            AppendLog(std::format(L"Recycle refusal result: hr=0x{:08X}, consents={}, conflicts={}, items={}.",
                                  static_cast<unsigned long>(completion.hr),
                                  completion.consentPromptCount,
                                  completion.conflictPromptCount,
                                  completion.sourceItemResults.size()));
            return false;
        }
        const auto& skipped = completion.sourceItemResults[0];
        const auto& removed = completion.sourceItemResults[1];
        return skipped && skipped->finalSourcePath == refusedPath.native() && skipped->status == S_FALSE &&
               skipped->completion == FileOperations::ItemCompletion::Skipped && skipped->sourceDisposition == FileOperations::SourceDisposition::Retained &&
               removed && removed->finalSourcePath == sibling.native() && removed->status == S_OK &&
               removed->completion == FileOperations::ItemCompletion::Completed && removed->sourceDisposition == FileOperations::SourceDisposition::Removed;
    };
    bool skippedLong = false;
    try
    {
        // Only this long path reports the explicit Shell refusal. The short sibling uses the real Recycle Bin.
        const RedSalamander::TestSupport::ScopedEnvironmentVariable refuseLong(L"REDSALAMANDER_FILEOPS_RECYCLE_LONG_PATH", longFile.native());
        skippedLong = skipRecycleRefusal(longFile, shortSibling, COPYENGINE_E_RECYCLE_PATH_TOO_LONG, longSourceUnchanged);
    }
    catch (const std::system_error& error)
    {
        AppendLog(std::format(L"Phase7_RecycleBinTestItemsPurged: long Recycle refusal setup failed (error {}).", error.code().value()));
    }
    std::vector<SelfTest::RecycledTestItem> shortJournal;
    const HRESULT shortTakeHr = SelfTest::TakeRecycledTestItems(shortJournal);
    std::ranges::move(shortJournal, std::back_inserter(journal));
    if (! skippedLong || FAILED(shortTakeHr) || shortJournal.size() != 1u)
    {
        Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: the exact long Skip and short Recycle must each settle once (passed={} journal={} hr=0x{:08X}).",
                         skippedLong,
                         shortJournal.size(),
                         static_cast<unsigned long>(shortTakeHr)));
        return true;
    }

    const auto findRecord = [&](const std::filesystem::path& original) noexcept -> const SelfTest::RecycledTestItem*
    {
        const auto found = std::ranges::find_if(
            journal, [&](const SelfTest::RecycledTestItem& record) noexcept { return _wcsicmp(record.originalPath.c_str(), original.c_str()) == 0; });
        return found != journal.end() ? std::addressof(*found) : nullptr;
    };
    const auto infoRecordOf = [](const SelfTest::RecycledTestItem& record) -> std::filesystem::path
    {
        const std::filesystem::path recycled = record.recycledPath;
        return recycled.parent_path() / (L"$I" + recycled.filename().native().substr(2u));
    };
    const auto isRecycleBinEntry = [](const SelfTest::RecycledTestItem& record) noexcept
    {
        const std::wstring name = std::filesystem::path(record.recycledPath).filename().native();
        return name.size() > 2u && _wcsnicmp(name.c_str(), L"$R", 2u) == 0;
    };
    const SelfTest::RecycledTestItem* const fileRecord     = findRecord(recycledFile);
    const SelfTest::RecycledTestItem* const treeRecord     = findRecord(recycledTree);
    const SelfTest::RecycledTestItem* const ordinaryRecord = findRecord(ordinary);
    const SelfTest::RecycledTestItem* const readOnlyRecord = findRecord(readOnly);
    const SelfTest::RecycledTestItem* const shortRecord    = findRecord(shortSibling);
    if (journal.size() != 5u || fileRecord == nullptr || treeRecord == nullptr || ordinaryRecord == nullptr || readOnlyRecord == nullptr ||
        shortRecord == nullptr || findRecord(longFile) != nullptr || ! std::ranges::all_of(journal, isRecycleBinEntry))
    {
        Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: the Local provider must journal only the five exact $R entries (records={} file='{}' tree='{}').",
                         journal.size(),
                         fileRecord != nullptr ? fileRecord->recycledPath : std::wstring(L"<none>"),
                         treeRecord != nullptr ? treeRecord->recycledPath : std::wstring(L"<none>")));
        return true;
    }

    const auto verifyRecycledPayload =
        [](const SelfTest::RecycledTestItem& record, const FILE_ID_INFO& originalId, std::string_view expected, bool& readOnlyAttribute) noexcept
    {
        const auto extended = MakeExtendedPathForSelfTest(std::filesystem::path(record.recycledPath));
        const wil::unique_hfile file(CreateFileW(extended.c_str(),
                                                 GENERIC_READ,
                                                 FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                 nullptr,
                                                 OPEN_EXISTING,
                                                 FILE_FLAG_OPEN_REPARSE_POINT,
                                                 nullptr));
        FILE_ID_INFO currentId{};
        FILE_ATTRIBUTE_TAG_INFO attributes{};
        if (! file || ! GetFileInformationByHandleEx(file.get(), FileIdInfo, &currentId, sizeof(currentId)) ||
            currentId.VolumeSerialNumber != originalId.VolumeSerialNumber || ! std::ranges::equal(currentId.FileId.Identifier, originalId.FileId.Identifier) ||
            ! GetFileInformationByHandleEx(file.get(), FileAttributeTagInfo, &attributes, sizeof(attributes)) ||
            (attributes.FileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0u)
            return false;
        readOnlyAttribute = (attributes.FileAttributes & FILE_ATTRIBUTE_READONLY) != 0u;
        std::array<char, 64> bytes{};
        DWORD read = 0u;
        return ReadFile(file.get(), bytes.data(), static_cast<DWORD>(bytes.size()), &read, nullptr) && std::string_view(bytes.data(), read) == expected;
    };
    const auto sourceRemoved = [](const std::filesystem::path& path) noexcept
    { return GetFileAttributesW(path.c_str()) == INVALID_FILE_ATTRIBUTES && GetLastError() == ERROR_FILE_NOT_FOUND; };
    bool ordinaryAttributes = false;
    bool readOnlyAttributes = false;
    if (! sourceRemoved(ordinary) || ! sourceRemoved(readOnly) || ! verifyRecycledPayload(*ordinaryRecord, ordinaryId, ordinaryBytes, ordinaryAttributes) ||
        ! verifyRecycledPayload(*readOnlyRecord, readOnlyId, readOnlyBytes, readOnlyAttributes))
    {
        Fail(L"Phase7_RecycleBinTestItemsPurged: pane F8 must remove both source names and preserve both exact identities and payloads in the Recycle Bin.");
        return true;
    }
    AppendLog(std::format(L"Phase7_RecycleBinTestItemsPurged: pane F8 recycled both exact payloads with zero prompts (bin READONLY ordinary={}, read-only={}).",
                          ordinaryAttributes,
                          readOnlyAttributes));
    bool shortAttributes = false;
    if (! sourceRemoved(shortSibling) || ! verifyRecycledPayload(*shortRecord, shortId, shortBytes, shortAttributes))
    {
        Fail(L"Phase7_RecycleBinTestItemsPurged: Skip must let the real short sibling reach the Recycle Bin with the exact identity and bytes.");
        return true;
    }
    AppendLog(L"Phase7_RecycleBinTestItemsPurged: the long path stayed unchanged after its one Skip; the short sibling reached the Recycle Bin.");

    std::error_code ec;
    const auto countInRecycleBin = [&]() noexcept -> unsigned int
    {
        unsigned int present = 0u;
        for (const SelfTest::RecycledTestItem& record : journal)
        {
            present += (std::filesystem::exists(record.recycledPath, ec) || std::filesystem::exists(infoRecordOf(record), ec)) ? 1u : 0u;
        }
        return present;
    };
    const unsigned int presentBefore = countInRecycleBin();
    if (presentBefore != 5u || ! std::filesystem::is_regular_file(infoRecordOf(*fileRecord), ec) ||
        ! std::filesystem::is_directory(treeRecord->recycledPath, ec))
    {
        Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: all five items must be in the Recycle Bin before the purge (present={}).", presentBefore));
        return true;
    }

    // Forged records are refused and delete nothing: an original outside every sandbox, an entry
    // outside $Recycle.Bin, and a $I record that names another original.
    const SelfTest::RecycledTestItem outsideOriginal{(recycledFile.root_path() / L"Windows" / L"rspurge-not-a-test-item.txt").native(),
                                                     fileRecord->recycledPath};
    const SelfTest::RecycledTestItem outsideRecycleBin{fileRecord->originalPath, decoyRecycled.native()};
    const SelfTest::RecycledTestItem mismatchedInfo{treeRecord->originalPath, fileRecord->recycledPath};
    for (const SelfTest::RecycledTestItem* forged : {&outsideOriginal, &outsideRecycleBin, &mismatchedInfo})
    {
        if (SelfTest::PurgeRecycledTestItem(*forged).empty())
        {
            Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: the purge accepted a forged record (original '{}', entry '{}').",
                             forged->originalPath,
                             forged->recycledPath));
            return true;
        }
    }
    if (countInRecycleBin() != 5u || ! std::filesystem::exists(decoyRecycled, ec))
    {
        Fail(L"Phase7_RecycleBinTestItemsPurged: a refused forged record must not delete anything.");
        return true;
    }

    for (const SelfTest::RecycledTestItem& record : journal)
    {
        if (const std::wstring leak = SelfTest::PurgeRecycledTestItem(record); ! leak.empty())
        {
            Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: {}", leak));
            return true;
        }
    }
    const unsigned int presentAfter = countInRecycleBin();
    std::vector<SelfTest::RecycledTestItem> laterJournal;
    const HRESULT laterTakeHr = SelfTest::TakeRecycledTestItems(laterJournal);
    if (presentAfter != 0u || laterTakeHr != S_OK || ! laterJournal.empty() || ! SelfTest::PurgeRecycledTestItem(*fileRecord).empty())
    {
        Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: the purge must leave none of the case's items in the Recycle Bin and an empty journal "
                         L"(present={} laterRecords={} take=0x{:08X}).",
                         presentAfter,
                         laterJournal.size(),
                         static_cast<unsigned long>(laterTakeHr)));
        return true;
    }

    const bool volumeLimitFixture = GetEnvVarTrimmed(L"REDSALAMANDER_FILEOPS_RECYCLE_OVERSIZED") == L"1";
    const bool quotaFixture       = GetEnvVarTrimmed(L"REDSALAMANDER_FILEOPS_RECYCLE_QUOTA") == L"1";
    if (volumeLimitFixture && quotaFixture)
    {
        Fail(L"Phase7_RecycleBinTestItemsPurged: select one isolated oversized Recycle fixture.");
        return true;
    }
    if (volumeLimitFixture || quotaFixture)
    {
        constexpr std::string_view kMarker    = "I71 oversized Recycle fixture";
        constexpr uint64_t kOneGiB            = 1ull << 30u;
        constexpr uint64_t kMaxAllocatedBytes = 1ull << 20u;
        constexpr uint64_t kQuotaFixtureBytes = 4ull << 20u;
        const auto oversizedPath              = purgeRoot / (uniqueStem + L"_oversized.txt");
        const auto extended                   = MakeExtendedPathForSelfTest(oversizedPath);
        ULARGE_INTEGER volumeSize{};
        if (oversizedPath.native().size() >= MAX_PATH || ! GetDiskFreeSpaceExW(purgeRoot.c_str(), nullptr, &volumeSize, nullptr) ||
            (quotaFixture && volumeSize.QuadPart <= kQuotaFixtureBytes) ||
            (volumeLimitFixture && volumeSize.QuadPart > static_cast<uint64_t>((std::numeric_limits<LONGLONG>::max)()) - kOneGiB))
        {
            Fail(L"Phase7_RecycleBinTestItemsPurged: the oversized fixture needs a short path and the owned volume size.");
            return true;
        }

        const LONGLONG logicalBytes = static_cast<LONGLONG>(quotaFixture ? kQuotaFixtureBytes : volumeSize.QuadPart + kOneGiB);
        const auto openFixture      = [&](DWORD access, DWORD disposition) noexcept
        {
            return wil::unique_hfile(CreateFileW(
                extended.c_str(), access, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, disposition, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
        };
        auto oversized    = openFixture(GENERIC_READ | GENERIC_WRITE, CREATE_NEW);
        DWORD transferred = 0u;
        LARGE_INTEGER end{};
        end.QuadPart = logicalBytes;
        FILE_BASIC_INFO basic{};
        FILE_COMPRESSION_INFO storage{};
        FILE_ID_INFO original{};
        if (! oversized || (volumeLimitFixture && ! DeviceIoControl(oversized.get(), FSCTL_SET_SPARSE, nullptr, 0u, nullptr, 0u, &transferred, nullptr)) ||
            ! WriteFile(oversized.get(), kMarker.data(), static_cast<DWORD>(kMarker.size()), &transferred, nullptr) || transferred != kMarker.size() ||
            ! SetFilePointerEx(oversized.get(), end, nullptr, FILE_BEGIN) || ! SetEndOfFile(oversized.get()) || ! FlushFileBuffers(oversized.get()) ||
            ! GetFileInformationByHandleEx(oversized.get(), FileBasicInfo, &basic, sizeof(basic)) ||
            ! GetFileInformationByHandleEx(oversized.get(), FileCompressionInfo, &storage, sizeof(storage)) || storage.CompressedFileSize.QuadPart < 0 ||
            ! GetFileInformationByHandleEx(oversized.get(), FileIdInfo, &original, sizeof(original)))
        {
            Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: the oversized fixture was unavailable (error {}).", GetLastError()));
            return true;
        }
        const bool expectedStorage =
            quotaFixture
                ? (basic.FileAttributes & (FILE_ATTRIBUTE_SPARSE_FILE | FILE_ATTRIBUTE_COMPRESSED)) == 0u && storage.CompressedFileSize.QuadPart >= logicalBytes
                : (basic.FileAttributes & FILE_ATTRIBUTE_SPARSE_FILE) != 0u && static_cast<uint64_t>(storage.CompressedFileSize.QuadPart) <= kMaxAllocatedBytes;
        if (! expectedStorage)
        {
            Fail(L"Phase7_RecycleBinTestItemsPurged: the oversized fixture has the wrong allocation shape.");
            return true;
        }
        oversized.reset();

        const HRESULT status = state.fsLocal->DeleteItem(oversizedPath.c_str(), FILESYSTEM_FLAG_USE_RECYCLE_BIN, nullptr, nullptr, nullptr);
        std::vector<SelfTest::RecycledTestItem> oversizedJournal;
        const HRESULT journalStatus   = SelfTest::TakeRecycledTestItems(oversizedJournal);
        const size_t oversizedRecords = oversizedJournal.size();
        std::ranges::move(oversizedJournal, std::back_inserter(journal));
        AppendLog(std::format(L"Oversized Shell Recycle: logicalBytes={} allocatedBytes={} status=0x{:08X} journal={} journalStatus=0x{:08X}.",
                              logicalBytes,
                              storage.CompressedFileSize.QuadPart,
                              static_cast<unsigned long>(status),
                              oversizedRecords,
                              static_cast<unsigned long>(journalStatus)));

        const auto oversizedSourceUnchanged = [&]() noexcept
        {
            const auto retained = openFixture(GENERIC_READ, OPEN_EXISTING);
            LARGE_INTEGER retainedSize{};
            FILE_ID_INFO retainedId{};
            std::array<char, kMarker.size()> marker{};
            DWORD read = 0u;
            return retained && GetFileSizeEx(retained.get(), &retainedSize) && retainedSize.QuadPart == logicalBytes &&
                   GetFileInformationByHandleEx(retained.get(), FileIdInfo, &retainedId, sizeof(retainedId)) &&
                   retainedId.VolumeSerialNumber == original.VolumeSerialNumber &&
                   std::ranges::equal(retainedId.FileId.Identifier, original.FileId.Identifier) &&
                   ReadFile(retained.get(), marker.data(), static_cast<DWORD>(marker.size()), &read, nullptr) && read == marker.size() &&
                   std::string_view(marker.data(), marker.size()) == kMarker;
        };
        if (status != COPYENGINE_E_RECYCLE_SIZE_TOO_BIG || journalStatus != S_OK || oversizedRecords != 0u || ! oversizedSourceUnchanged())
        {
            Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: direct oversized Recycle must return the size refusal and keep the original (missing={}).",
                             sourceRemoved(oversizedPath)));
            return true;
        }

        const auto sibling                      = purgeRoot / (uniqueStem + L"_oversize_sibling.txt");
        constexpr std::string_view siblingBytes = "independent oversized Recycle sibling";
        FILE_ID_INFO siblingId{};
        if (! SelfTest::WriteTextFile(sibling, siblingBytes) || ! readId(sibling, siblingId))
        {
            Fail(L"Phase7_RecycleBinTestItemsPurged: could not seed and identify the short oversized-fixture sibling.");
            return true;
        }
        const bool skippedOversized = skipRecycleRefusal(oversizedPath, sibling, COPYENGINE_E_RECYCLE_SIZE_TOO_BIG, oversizedSourceUnchanged);
        std::vector<SelfTest::RecycledTestItem> mixedJournal;
        const HRESULT mixedTakeHr = SelfTest::TakeRecycledTestItems(mixedJournal);
        const size_t mixedCount   = mixedJournal.size();
        std::ranges::move(mixedJournal, std::back_inserter(journal));
        bool siblingReadOnly = false;
        if (! skippedOversized || mixedTakeHr != S_OK || mixedCount != 1u || _wcsicmp(journal.back().originalPath.c_str(), sibling.c_str()) != 0 ||
            ! sourceRemoved(sibling) || ! isRecycleBinEntry(journal.back()) ||
            ! verifyRecycledPayload(journal.back(), siblingId, siblingBytes, siblingReadOnly) || ! oversizedSourceUnchanged())
        {
            Fail(L"Phase7_RecycleBinTestItemsPurged: one oversized Skip must retain the exact original and recycle its exact sibling.");
            return true;
        }
        if (const std::wstring leak = SelfTest::PurgeRecycledTestItem(journal.back()); ! leak.empty())
        {
            Fail(std::format(L"Phase7_RecycleBinTestItemsPurged: the sibling's exact bin entry was not purged: {}.", leak));
            return true;
        }
        AppendLog(
            quotaFixture
                ? L"The 1 MiB bin quota kept the exact allocated 4 MiB original after one item-specific Skip and recycled and purged the exact small sibling."
                : L"Oversized Shell Recycle kept the exact sparse original after one item-specific Skip and recycled and purged the exact small sibling.");
    }
    AppendLog(std::format(L"Phase7_RecycleBinTestItemsPurged: Recycle Bin items for this case before={} after={}", presentBefore, presentAfter));
    NextStep(state, SelfTestState::Step::Phase8_DefaultBandwidthLimitFromSettings);
    return false;
}
#endif
#if defined(FILEOPS_SELFTEST_INCLUDE_PHASE8)

case SelfTestState::Step::Phase8_DefaultBandwidthLimitFromSettings:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        if (g_settings.fileOperations.has_value())
        {
            EnsureFileOperationsSettingsForSelfTest().defaultBandwidthLimitBytesPerSecond = 0;
        }
        if (state.infoDummy && ! state.defaultSpeedLimitDummyConfigSnapshot.empty())
        {
            static_cast<void>(SetPluginConfiguration(state.infoDummy.get(), state.defaultSpeedLimitDummyConfigSnapshot));
            state.defaultSpeedLimitDummyConfigSnapshot.clear();
        }
        Fail(L"Phase8_DefaultBandwidthLimitFromSettings timed out.");
        return true;
    }

    constexpr uint64_t kFileBytes                             = 4ull * 1024ull * 1024ull;
    constexpr uint64_t kDefaultBandwidthLimitBytesPerSecond   = 1ull * 1024ull * 1024ull;
    const std::wstring dummySourceRoot                        = L"/default-bandwidth-src";
    const std::wstring dummyBaselineDestinationRoot           = L"/default-bandwidth-dst-baseline";
    const std::wstring dummyCandidateDestinationRoot          = L"/default-bandwidth-dst-candidate";
    const std::filesystem::path dummySourceFile               = std::filesystem::path(dummySourceRoot) / L"payload.bin";
    const std::filesystem::path dummyBaselineDestinationFile  = std::filesystem::path(dummyBaselineDestinationRoot) / L"payload.bin";
    const std::filesystem::path dummyCandidateDestinationFile = std::filesystem::path(dummyCandidateDestinationRoot) / L"payload.bin";

    const auto restoreDefaultBandwidthState = [&]() noexcept
    {
        if (g_settings.fileOperations.has_value())
        {
            EnsureFileOperationsSettingsForSelfTest().defaultBandwidthLimitBytesPerSecond = 0;
        }
        if (state.infoDummy && ! state.defaultSpeedLimitDummyConfigSnapshot.empty())
        {
            static_cast<void>(SetPluginConfiguration(state.infoDummy.get(), state.defaultSpeedLimitDummyConfigSnapshot));
            state.defaultSpeedLimitDummyConfigSnapshot.clear();
        }
    };

    wil::com_ptr<IFileSystemIO> dummyIo;
    if (FAILED(state.fsDummy->QueryInterface(IID_PPV_ARGS(dummyIo.addressof()))) || ! dummyIo)
    {
        restoreDefaultBandwidthState();
        Fail(L"Dummy filesystem does not support IFileSystemIO for default bandwidth validation.");
        return true;
    }

    const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);

    if (state.stepState == 0)
    {
        state.taskA.reset();
        state.taskB.reset();
        state.defaultSpeedLimitBaselineUs   = 0;
        state.defaultSpeedLimitCandidateUs  = 0;
        state.defaultSpeedLimitRunStartTick = 0;
        state.defaultSpeedLimitDummyConfigSnapshot.clear();

        if (! g_settings.fileOperations.has_value())
        {
            g_settings.fileOperations.emplace();
        }
        EnsureFileOperationsSettingsForSelfTest().defaultBandwidthLimitBytesPerSecond = 0;

        if (! BackupPluginConfiguration(state.infoDummy.get(), state.defaultSpeedLimitDummyConfigSnapshot))
        {
            restoreDefaultBandwidthState();
            Fail(L"Failed to snapshot dummy configuration for default bandwidth validation.");
            return true;
        }

        constexpr std::string_view kDummyConfig =
            R"json({"maxChildrenPerDirectory":42,"maxDepth":10,"seed":42,"latencyMs":0,"streamChunkLatencyMs":0,"virtualSpeedLimit":"0"})json";
        if (! SetPluginConfiguration(state.infoDummy.get(), std::string(kDummyConfig)))
        {
            restoreDefaultBandwidthState();
            Fail(L"Failed to apply deterministic dummy configuration for default bandwidth validation.");
            return true;
        }

        if (! EnsureDummyFolderExists(state.fsDummy.get(), dummySourceRoot) || ! EnsureDummyFolderExists(state.fsDummy.get(), dummyBaselineDestinationRoot) ||
            ! EnsureDummyFolderExists(state.fsDummy.get(), dummyCandidateDestinationRoot))
        {
            restoreDefaultBandwidthState();
            Fail(L"Failed to create dummy folders for default bandwidth validation.");
            return true;
        }

        if (! WritePatternFileFsIo(dummyIo, dummySourceFile, kFileBytes))
        {
            restoreDefaultBandwidthState();
            Fail(L"Failed to seed dummy source file for default bandwidth validation.");
            return true;
        }

        state.taskA = StartFileOperationAndGetId(state.fileOps,
                                                 FILESYSTEM_COPY,
                                                 FolderWindow::Pane::Right,
                                                 FolderWindow::Pane::Left,
                                                 state.fsDummy,
                                                 {dummySourceFile},
                                                 std::filesystem::path(dummyBaselineDestinationRoot),
                                                 flags,
                                                 false,
                                                 0,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                 false,
                                                 state.fsDummy);
        if (! state.taskA.has_value())
        {
            restoreDefaultBandwidthState();
            Fail(L"Failed to start baseline default-bandwidth copy.");
            return true;
        }

        state.defaultSpeedLimitRunStartTick = nowTick;
        state.stepState                     = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        if (auto* task = state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr)
        {
            const uint64_t currentLimit = task->_desiredSpeedLimitBytesPerSecond.load(std::memory_order_acquire);
            if (currentLimit != 0)
            {
                restoreDefaultBandwidthState();
                Fail(std::format(L"Baseline task should inherit unlimited speed, observed {} B/s.", currentLimit));
                return true;
            }
        }

        const auto completionIt = state.taskA.has_value() ? state.completedTasks.find(state.taskA.value()) : state.completedTasks.end();
        if (completionIt == state.completedTasks.end())
        {
            return false;
        }

        const CompletedTaskInfo& completion = completionIt->second;
        if (FAILED(completion.hr))
        {
            restoreDefaultBandwidthState();
            Fail(std::format(L"Baseline default-bandwidth copy failed: 0x{:08X}.", static_cast<unsigned long>(completion.hr)));
            return true;
        }

        uint64_t copiedSize = 0;
        if (! GetFileSizeFsIo(dummyIo, dummyBaselineDestinationFile, copiedSize) || copiedSize != kFileBytes)
        {
            restoreDefaultBandwidthState();
            Fail(L"Baseline default-bandwidth copy produced the wrong output size.");
            return true;
        }

        state.defaultSpeedLimitBaselineUs = (state.defaultSpeedLimitRunStartTick != 0 && completion.completionTick >= state.defaultSpeedLimitRunStartTick)
                                                ? static_cast<uint64_t>(completion.completionTick - state.defaultSpeedLimitRunStartTick) * 1000ull
                                                : 0ull;

        EnsureFileOperationsSettingsForSelfTest().defaultBandwidthLimitBytesPerSecond = kDefaultBandwidthLimitBytesPerSecond;
        state.taskB = StartFileOperationAndGetId(state.fileOps,
                                                 FILESYSTEM_COPY,
                                                 FolderWindow::Pane::Right,
                                                 FolderWindow::Pane::Left,
                                                 state.fsDummy,
                                                 {dummySourceFile},
                                                 std::filesystem::path(dummyCandidateDestinationRoot),
                                                 flags,
                                                 false,
                                                 0,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                 false,
                                                 state.fsDummy);
        if (! state.taskB.has_value())
        {
            restoreDefaultBandwidthState();
            Fail(L"Failed to start candidate default-bandwidth copy.");
            return true;
        }

        state.defaultSpeedLimitRunStartTick = nowTick;
        state.stepState                     = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        auto* task = state.taskB.has_value() ? state.fileOps->FindTask(state.taskB.value()) : nullptr;
        if (task)
        {
            const uint64_t currentLimit = task->_desiredSpeedLimitBytesPerSecond.load(std::memory_order_acquire);
            if (currentLimit != kDefaultBandwidthLimitBytesPerSecond)
            {
                restoreDefaultBandwidthState();
                Fail(std::format(L"Candidate task should inherit {} B/s, observed {} B/s.", kDefaultBandwidthLimitBytesPerSecond, currentLimit));
                return true;
            }
        }

        const auto completionIt = state.taskB.has_value() ? state.completedTasks.find(state.taskB.value()) : state.completedTasks.end();
        if (completionIt == state.completedTasks.end())
        {
            return false;
        }

        const CompletedTaskInfo& completion = completionIt->second;
        if (FAILED(completion.hr))
        {
            restoreDefaultBandwidthState();
            Fail(std::format(L"Candidate default-bandwidth copy failed: 0x{:08X}.", static_cast<unsigned long>(completion.hr)));
            return true;
        }

        uint64_t copiedSize = 0;
        if (! GetFileSizeFsIo(dummyIo, dummyCandidateDestinationFile, copiedSize) || copiedSize != kFileBytes)
        {
            restoreDefaultBandwidthState();
            Fail(L"Candidate default-bandwidth copy produced the wrong output size.");
            return true;
        }

        state.defaultSpeedLimitCandidateUs = (state.defaultSpeedLimitRunStartTick != 0 && completion.completionTick >= state.defaultSpeedLimitRunStartTick)
                                                 ? static_cast<uint64_t>(completion.completionTick - state.defaultSpeedLimitRunStartTick) * 1000ull
                                                 : 0ull;

        const std::wstring detail = std::format(L"fileBytes={} defaultLimit={} source={} baselineDestination={} candidateDestination={}",
                                                kFileBytes,
                                                kDefaultBandwidthLimitBytesPerSecond,
                                                dummySourceFile.native(),
                                                dummyBaselineDestinationRoot,
                                                dummyCandidateDestinationRoot);
        Debug::Perf::Emit(L"FileOps.SelfTest.DefaultBandwidthLimitBaseline", detail, state.defaultSpeedLimitBaselineUs, kFileBytes, 0, S_OK);
        Debug::Perf::Emit(L"FileOps.SelfTest.DefaultBandwidthLimitCandidate",
                          detail,
                          state.defaultSpeedLimitCandidateUs,
                          kFileBytes,
                          kDefaultBandwidthLimitBytesPerSecond,
                          S_OK);
        const uint64_t slowdownUs = (state.defaultSpeedLimitCandidateUs > state.defaultSpeedLimitBaselineUs)
                                        ? (state.defaultSpeedLimitCandidateUs - state.defaultSpeedLimitBaselineUs)
                                        : 0ull;
        Debug::Perf::Emit(
            L"FileOps.SelfTest.DefaultBandwidthLimitSlowdown", detail, slowdownUs, state.defaultSpeedLimitBaselineUs, state.defaultSpeedLimitCandidateUs, S_OK);

        AppendLog(std::format(L"Phase8_DefaultBandwidthLimitFromSettings baseline={}us candidate={}us defaultLimit={}B/s",
                              state.defaultSpeedLimitBaselineUs,
                              state.defaultSpeedLimitCandidateUs,
                              kDefaultBandwidthLimitBytesPerSecond));

        if (state.defaultSpeedLimitBaselineUs == 0 || state.defaultSpeedLimitCandidateUs == 0)
        {
            restoreDefaultBandwidthState();
            Fail(L"Default bandwidth validation captured zero duration.");
            return true;
        }

        const uint64_t expectedMinCandidateUs = (((kFileBytes * 1000000ull) / kDefaultBandwidthLimitBytesPerSecond) * 70ull) / 100ull;
        if (state.defaultSpeedLimitCandidateUs < expectedMinCandidateUs)
        {
            restoreDefaultBandwidthState();
            Fail(std::format(L"Default bandwidth limit did not slow the candidate enough: candidate={}us expectedAtLeast={}us.",
                             state.defaultSpeedLimitCandidateUs,
                             expectedMinCandidateUs));
            return true;
        }

        if (state.defaultSpeedLimitCandidateUs <= (state.defaultSpeedLimitBaselineUs + 1'500'000ull))
        {
            restoreDefaultBandwidthState();
            Fail(std::format(L"Default bandwidth limit slowdown too small: baseline={}us candidate={}us.",
                             state.defaultSpeedLimitBaselineUs,
                             state.defaultSpeedLimitCandidateUs));
            return true;
        }

        restoreDefaultBandwidthState();
        NextStep(state, SelfTestState::Step::Phase8_TightDefaults_NoOverwrite);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase8_TightDefaults_NoOverwrite:
{
    using Task              = FolderWindow::FileOperationState::Task;
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick))
    {
        Fail(L"Phase8_TightDefaults_NoOverwrite timed out.");
        return true;
    }

    const std::filesystem::path srcDir  = state.tempRoot / L"defaults-src";
    const std::filesystem::path dstDir  = state.tempRoot / L"defaults-dst";
    const std::filesystem::path srcFile = srcDir / L"conflict.bin";
    const std::filesystem::path dstFile = dstDir / L"conflict.bin";

    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstDir))
        {
            Fail(L"Failed to reset defaults-src/defaults-dst directories.");
            return true;
        }

        if (! WriteTestFile(srcFile, 4096) || ! WriteTestFile(dstFile, 8192))
        {
            Fail(L"Failed to write conflict test files.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(
            state.fileOps, FILESYSTEM_COPY, FolderWindow::Pane::Left, FolderWindow::Pane::Right, state.fsLocal, {srcFile}, dstDir, flags, false);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start no-overwrite copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            if (state.completedTasks.contains(state.taskA.value()))
            {
                Fail(L"No-overwrite copy completed without the required existing-file conflict prompt.");
                return true;
            }
            return false;
        }
        if (prompt->bucket != Task::ConflictBucket::RegularFileExists || ! PromptHasAction(prompt.value(), Task::ConflictAction::Skip) ||
            ! PromptHasAction(prompt.value(), Task::ConflictAction::Overwrite) || ! PromptHasAction(prompt.value(), Task::ConflictAction::KeepBoth))
        {
            Fail(L"No-overwrite copy did not expose the regular-file Exists decision set.");
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Skip, false);
        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        const auto it = state.completedTasks.find(state.taskA.value());
        if (it == state.completedTasks.end())
        {
            return false;
        }

        const HRESULT expectedHr = S_FALSE;
        if (it->second.hr != expectedHr)
        {
            Fail(std::format(L"Expected intentionally skipped no-overwrite copy to finish with S_FALSE (0x{:08X}), got 0x{:08X}.",
                             static_cast<unsigned long>(expectedHr),
                             static_cast<unsigned long>(it->second.hr)));
            return true;
        }

        std::error_code ec;
        const auto size = std::filesystem::file_size(dstFile, ec);
        if (ec || size != 8192u)
        {
            Fail(L"Destination file size changed despite no-overwrite copy failure.");
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase8_InvalidDestinationRejected);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase8_InvalidDestinationRejected:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick))
    {
        Fail(L"Phase8_InvalidDestinationRejected timed out.");
        return true;
    }

    const std::filesystem::path srcDir          = state.tempRoot / L"invalid-dest-src";
    const std::filesystem::path childDir        = srcDir / L"child";
    const std::filesystem::path srcFile         = srcDir / L"ok.bin";
    const std::filesystem::path nestedFile      = childDir / L"nested.bin";
    const std::filesystem::path referenceDir    = state.tempRoot / L"invalid-dest-reference";
    const std::filesystem::path sourceReference = referenceDir / L"ok.bin";
    const std::filesystem::path nestedReference = referenceDir / L"nested.bin";

    if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(childDir) || ! RecreateEmptyDirectory(referenceDir) ||
        ! WriteFilledTestFile(srcFile, 4099u, 0xA7u) || ! WriteFilledTestFile(sourceReference, 4099u, 0xA7u) ||
        ! WriteFilledTestFile(nestedFile, 2053u, 0x3Cu) || ! WriteFilledTestFile(nestedReference, 2053u, 0x3Cu))
    {
        Fail(L"Direct copy-into-self test failed to seed its complete source tree and references.");
        return true;
    }
    for (const bool afterAdmission : std::array<bool, 2>{{false, true}})
    {
        if (afterAdmission)
        {
            uint64_t taskId           = 0u;
            const HRESULT admissionHr = state.fileOps->AdmitOperation(FILESYSTEM_COPY,
                                                                      FolderWindow::Pane::Left,
                                                                      FolderWindow::Pane::Right,
                                                                      state.fsLocal,
                                                                      {srcDir},
                                                                      childDir,
                                                                      static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE),
                                                                      false,
                                                                      0u,
                                                                      FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                                      false,
                                                                      state.fsLocal,
                                                                      &taskId);
            if (admissionHr != E_INVALIDARG || taskId != 0u || state.fileOps->HasActiveOperations())
            {
                Fail(L"Direct copy-into-self must reject normal admission with E_INVALIDARG and no task.");
                return true;
            }
        }

        // Observe only the known owned directories; never descend through the junction
        // or a discovered child. Exact no-follow membership rejects stages and extra trees.
        constexpr DWORD kShapeMask = FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT;
        std::vector<std::pair<std::filesystem::path, DWORD>> expectedInventory{
            {childDir, FILE_ATTRIBUTE_DIRECTORY},
            {srcFile, 0u},
            {nestedFile, 0u},
            {sourceReference, 0u},
            {nestedReference, 0u},
        };
        std::ranges::sort(expectedInventory);
        std::vector<std::pair<std::filesystem::path, DWORD>> actualInventory;
        std::error_code inventoryError;
        for (const auto& directory : std::array{srcDir, childDir, referenceDir})
        {
            const DWORD attributes = GetFileAttributesW(directory.c_str());
            if (attributes == INVALID_FILE_ATTRIBUTES || (attributes & kShapeMask) != FILE_ATTRIBUTE_DIRECTORY)
            {
                Fail(L"Direct copy-into-self changed a known directory into a missing or reparse object.");
                return true;
            }
            std::filesystem::directory_iterator entry(directory, std::filesystem::directory_options::none, inventoryError);
            if (inventoryError)
            {
                Fail(L"Direct copy-into-self could not read its closed inventory.");
                return true;
            }
            for (; entry != std::filesystem::directory_iterator{}; entry.increment(inventoryError))
            {
                const DWORD entryAttributes = GetFileAttributesW(entry->path().c_str());
                if (inventoryError || entryAttributes == INVALID_FILE_ATTRIBUTES || actualInventory.size() >= expectedInventory.size())
                {
                    Fail(L"Direct copy-into-self found an unexpected entry or inventory error.");
                    return true;
                }
                actualInventory.emplace_back(entry->path(), entryAttributes & kShapeMask);
            }
            if (inventoryError)
            {
                Fail(L"Direct copy-into-self could not finish its closed inventory.");
                return true;
            }
        }
        std::ranges::sort(actualInventory);
        if (actualInventory != expectedInventory)
        {
            Fail(L"Direct copy-into-self changed the complete owned tree or retained an unexpected sibling.");
            return true;
        }

        wil::com_ptr<IFileSystemIO> localIo;
        if (! state.fsLocal.try_query_to(localIo.put()) || ! localIo)
        {
            Fail(L"Direct copy-into-self could not acquire Local content IO.");
            return true;
        }
        const std::array sourcePaths{srcFile, nestedFile};
        const std::array referencePaths{sourceReference, nestedReference};
        const std::array<size_t, 2> expectedSizes{{4099u, 2053u}};
        const std::array<unsigned char, 2> expectedValues{{0xA7u, 0x3Cu}};
        for (size_t index = 0u; index < sourcePaths.size(); ++index)
        {
            std::string bytes;
            const std::string seededBytes(expectedSizes[index], static_cast<char>(expectedValues[index]));
            if (! FilesEqualBytes(sourcePaths[index], referencePaths[index]) || ! ReadFileTextFsIo(localIo, sourcePaths[index], bytes) || bytes != seededBytes)
            {
                Fail(L"Direct copy-into-self changed exact original source/reference bytes.");
                return true;
            }
            Common::Crypto::Blake3Hasher originalHasher;
            originalHasher.Update(std::as_bytes(std::span<const char>(seededBytes.data(), seededBytes.size())));
            Common::Crypto::Blake3Hasher currentHasher;
            currentHasher.Update(std::as_bytes(std::span<const char>(bytes.data(), bytes.size())));
            const auto originalDigest = originalHasher.Finalize();
            const auto currentDigest  = currentHasher.Finalize();
            if (currentDigest != originalDigest)
            {
                Fail(L"Direct copy-into-self changed canonical source BLAKE3.");
                return true;
            }
            AppendLog(std::format(L"Direct copy-into-self phase={} path={} bytes={} original BLAKE3={} observed BLAKE3={}",
                                  afterAdmission ? L"after-admission" : L"before-admission",
                                  sourcePaths[index].native(),
                                  bytes.size(),
                                  Utf16FromUtf8ForFileOpsSelfTest(Common::Crypto::EncodeHexDigest(originalDigest)),
                                  Utf16FromUtf8ForFileOpsSelfTest(Common::Crypto::EncodeHexDigest(currentDigest))));
        }
    }
    NextStep(state, SelfTestState::Step::Phase8_InvalidSizeBytesRejected);
    return false;
}
case SelfTestState::Step::Phase8_InvalidSizeBytesRejected:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick))
    {
        Fail(L"Phase8_InvalidSizeBytesRejected timed out.");
        return true;
    }

    if (! state.fsDummy)
    {
        Fail(L"Phase8_InvalidSizeBytesRejected: dummy filesystem plugin was not loaded.");
        return true;
    }

    FileSystemOptions badOptions{};
    badOptions.sizeBytes                    = sizeof(FileSystemOptions) - 1u;
    badOptions.bandwidthLimitBytesPerSecond = 0;

    const HRESULT copyHr = state.fsDummy->CopyItem(L"/src.bin", L"/dst.bin", FILESYSTEM_FLAG_NONE, &badOptions, nullptr, nullptr);
    if (copyHr != E_INVALIDARG)
    {
        Fail(std::format(L"Expected CopyItem to reject invalid FileSystemOptions::sizeBytes with E_INVALIDARG, got 0x{:08X}.",
                         static_cast<unsigned long>(copyHr)));
        return true;
    }

    wil::com_ptr<IFileSystemDirectoryOperations> dirOps;
    const HRESULT qiDirHr = state.fsDummy->QueryInterface(IID_PPV_ARGS(dirOps.addressof()));
    if (FAILED(qiDirHr) || ! dirOps)
    {
        Fail(std::format(L"Phase8_InvalidSizeBytesRejected: dummy filesystem missing IFileSystemDirectoryOperations (hr=0x{:08X}).",
                         static_cast<unsigned long>(qiDirHr)));
        return true;
    }

    FileSystemDirectorySizeResult badSize{};
    badSize.sizeBytes = sizeof(FileSystemDirectorySizeResult) - 1u;

    const HRESULT sizeHr = dirOps->GetDirectorySize(L"/", FILESYSTEM_FLAG_NONE, nullptr, nullptr, &badSize);
    if (sizeHr != E_INVALIDARG)
    {
        Fail(std::format(L"Expected GetDirectorySize to reject invalid FileSystemDirectorySizeResult::sizeBytes with E_INVALIDARG, got 0x{:08X}.",
                         static_cast<unsigned long>(sizeHr)));
        return true;
    }

    wil::com_ptr<IFileSystemIO> io;
    const HRESULT qiIoHr = state.fsDummy->QueryInterface(IID_PPV_ARGS(io.addressof()));
    if (FAILED(qiIoHr) || ! io)
    {
        Fail(std::format(L"Phase8_InvalidSizeBytesRejected: dummy filesystem missing IFileSystemIO (hr=0x{:08X}).", static_cast<unsigned long>(qiIoHr)));
        return true;
    }

    FileSystemBasicInformation badBasic{};
    badBasic.sizeBytes = sizeof(FileSystemBasicInformation) - 1u;

    const HRESULT basicHr = io->GetFileBasicInformation(L"/src.bin", &badBasic);
    if (basicHr != E_INVALIDARG)
    {
        Fail(std::format(L"Expected GetFileBasicInformation to reject invalid FileSystemBasicInformation::sizeBytes with E_INVALIDARG, got 0x{:08X}.",
                         static_cast<unsigned long>(basicHr)));
        return true;
    }

    FileSystemRenamePair badRename{};
    badRename.sizeBytes  = sizeof(FileSystemRenamePair) - 1u;
    badRename.sourcePath = L"/src.bin";
    badRename.newName    = L"renamed.bin";

    const HRESULT renameHr = state.fsDummy->RenameItems(&badRename, 1, FILESYSTEM_FLAG_NONE, nullptr, nullptr, nullptr);
    if (renameHr != E_INVALIDARG)
    {
        Fail(std::format(L"Expected RenameItems to reject invalid FileSystemRenamePair::sizeBytes with E_INVALIDARG, got 0x{:08X}.",
                         static_cast<unsigned long>(renameHr)));
        return true;
    }

    NextStep(state, SelfTestState::Step::Phase8_PerItemOrchestration);
    return false;
}
case SelfTestState::Step::Phase8_PerItemOrchestration:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 240'000ull))
    {
        Fail(L"Phase8_PerItemOrchestration timed out.");
        return true;
    }

    const std::filesystem::path srcDir = state.tempRoot / L"peritem-src";
    const std::filesystem::path dstDir = state.tempRoot / L"peritem-dst";
    const std::filesystem::path fileA  = srcDir / L"big_a.bin";
    const std::filesystem::path fileB  = srcDir / L"big_b.bin";

    constexpr size_t kFileBytes = 8u * 1024u * 1024u;

    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstDir))
        {
            Fail(L"Failed to reset peritem-src/peritem-dst directories.");
            return true;
        }

        if (! WriteTestFile(fileA, kFileBytes) || ! WriteTestFile(fileB, kFileBytes))
        {
            Fail(L"Failed to write per-item source files.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {fileA, fileB},
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 1ull * 1024ull * 1024ull,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start per-item copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        FolderWindow::FileOperationState::Task* task = state.fileOps->FindTask(state.taskA.value());
        if (! task || ! task->HasStarted())
        {
            return false;
        }

        unsigned long totalItems = 0;
        uint64_t callbackCount   = 0;
        {
            std::scoped_lock lock(task->_progressMutex);
            totalItems    = task->_progressTotalItems;
            callbackCount = task->_progressCallbackCount;
        }

        if (callbackCount == 0)
        {
            return false;
        }

        if (totalItems != 2u)
        {
            Fail(std::format(L"Per-item progress totalItems expected 2, got {}.", totalItems));
            return true;
        }

        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        const auto it = state.completedTasks.find(state.taskA.value());
        if (it == state.completedTasks.end())
        {
            return false;
        }

        if (FAILED(it->second.hr))
        {
            Fail(std::format(L"Per-item copy task failed: 0x{:08X}.", static_cast<unsigned long>(it->second.hr)));
            return true;
        }

        const size_t dstCount = CountFiles(dstDir);
        if (dstCount != 2u)
        {
            Fail(std::format(L"Per-item copy output mismatch: expected 2 files, got {}.", dstCount));
            return true;
        }

        std::error_code ec;
        const auto sizeA = std::filesystem::file_size(dstDir / fileA.filename(), ec);
        if (ec || sizeA != kFileBytes)
        {
            Fail(L"Per-item destination file A has incorrect size.");
            return true;
        }
        ec.clear();
        const auto sizeB = std::filesystem::file_size(dstDir / fileB.filename(), ec);
        if (ec || sizeB != kFileBytes)
        {
            Fail(L"Per-item destination file B has incorrect size.");
            return true;
        }

        const uint64_t expectedTotalBytes = static_cast<uint64_t>(kFileBytes) * 2ull;
        if (it->second.discoveredTotalBytes != expectedTotalBytes || it->second.progressCompletedBytes != expectedTotalBytes)
        {
            Fail(std::format(L"Per-item byte aggregation mismatch: discovery={} progress={} expected={}.",
                             it->second.discoveredTotalBytes,
                             it->second.progressCompletedBytes,
                             expectedTotalBytes));
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase9_ConflictPrompt_OverwriteReplaceReadonly);
        return false;
    }

    return false;
}
#endif
#if defined(FILEOPS_SELFTEST_INCLUDE_PHASE9)

case SelfTestState::Step::Phase9_ConflictPrompt_OverwriteReplaceReadonly:
{
    using Task              = FolderWindow::FileOperationState::Task;
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        Fail(std::format(L"Phase9_ConflictPrompt_OverwriteReplaceReadonly timed out (stepState={} taskPresent={} promptActive={} "
                         L"sourceMetadata={} destinationMetadata={}).",
                         state.stepState,
                         task != nullptr ? 1 : 0,
                         prompt.has_value() ? 1 : 0,
                         prompt.has_value() && prompt->sourceMetadata.available ? 1 : 0,
                         prompt.has_value() && prompt->destinationMetadata.available ? 1 : 0));
        return true;
    }

    const std::filesystem::path srcDir                = state.tempRoot / L"conflict-src";
    const std::filesystem::path dstDir                = state.tempRoot / L"conflict-dst";
    const std::filesystem::path srcFile               = srcDir / L"conflict.bin";
    const std::filesystem::path dstFile               = dstDir / L"conflict.bin";
    const std::filesystem::path nativeMoveSource      = srcDir / L"native-move.bin";
    const std::filesystem::path nativeMoveDestination = dstDir / L"native-move.bin";

    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstDir))
        {
            Fail(L"Failed to reset conflict-src/conflict-dst directories.");
            return true;
        }

        if (! WriteTestFile(srcFile, 16 * 1024) || ! WriteTestFile(dstFile, 4 * 1024))
        {
            Fail(L"Failed to write conflict overwrite/read-only test files.");
            return true;
        }

        const DWORD attrs = GetFileAttributesW(dstFile.c_str());
        if (attrs == INVALID_FILE_ATTRIBUTES || ! SetFileAttributesW(dstFile.c_str(), attrs | FILE_ATTRIBUTE_READONLY))
        {
            Fail(L"Failed to set destination file to read-only.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {srcFile},
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start overwrite/readonly conflict copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        Task* task        = state.fileOps ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }
        if (! prompt->sourceMetadata.available || ! prompt->destinationMetadata.available)
        {
            return false;
        }

        if (prompt->bucket != Task::ConflictBucket::ReadOnlyRegularFileExists)
        {
            Fail(L"Expected combined read-only file collision bucket.");
            return true;
        }

        if (! PromptHasAction(prompt.value(), Task::ConflictAction::ReplaceReadOnly) || ! PromptHasAction(prompt.value(), Task::ConflictAction::KeepBoth) ||
            PromptHasAction(prompt.value(), Task::ConflictAction::Overwrite))
        {
            Fail(L"Combined read-only file collision must offer Replace read-only and Keep both, but not Overwrite.");
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::ReplaceReadOnly, false);
        state.stepState = 3;
        return false;
    }

    if (state.stepState == 3)
    {
        const auto it = state.completedTasks.find(state.taskA.value());
        if (it == state.completedTasks.end())
        {
            return false;
        }

        if (FAILED(it->second.hr))
        {
            Fail(std::format(L"Conflict copy task failed: 0x{:08X}.", static_cast<unsigned long>(it->second.hr)));
            return true;
        }

        std::error_code ec;
        const auto size = std::filesystem::file_size(dstFile, ec);
        if (ec || size != 16u * 1024u)
        {
            Fail(L"Destination file size mismatch after overwrite/readonly resolution.");
            return true;
        }

        const DWORD attrs = GetFileAttributesW(dstFile.c_str());
        if (attrs == INVALID_FILE_ATTRIBUTES || (attrs & FILE_ATTRIBUTE_READONLY) != 0)
        {
            Fail(L"Destination file is still read-only after ReplaceReadOnly resolution.");
            return true;
        }

        if (! WriteTestFile(nativeMoveSource, 12u * 1024u) || ! WriteTestFile(nativeMoveDestination, 1024u))
        {
            Fail(L"Failed to seed Native Move overwrite inputs.");
            return true;
        }
        state.taskA = StartFileOperationAndGetId(state.fileOps,
                                                 FILESYSTEM_MOVE,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsLocal,
                                                 {nativeMoveSource},
                                                 dstDir,
                                                 static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE),
                                                 false,
                                                 0,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start Native Move overwrite task.");
            return true;
        }
        state.stepState = 4;
        return false;
    }

    if (state.stepState == 4)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            if (state.completedTasks.contains(state.taskA.value()))
            {
                Fail(L"Native Move overwrite completed without its typed Exists prompt.");
                return true;
            }
            return false;
        }
        if (prompt->bucket != Task::ConflictBucket::RegularFileExists || ! PromptHasAction(prompt.value(), Task::ConflictAction::Overwrite))
        {
            Fail(L"Native Move file collision must expose an executable Overwrite action.");
            return true;
        }
        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Overwrite, false);
        state.stepState = 5;
        return false;
    }

    if (state.stepState == 5)
    {
        const auto completed = state.completedTasks.find(state.taskA.value());
        if (completed == state.completedTasks.end())
        {
            return false;
        }
        std::error_code ec;
        const bool sourceStillExists = std::filesystem::exists(nativeMoveSource, ec);
        if (FAILED(completed->second.hr) || sourceStillExists || ec || ! FileSizeEquals(nativeMoveDestination, 12u * 1024u) ||
            completed->second.conflictExpectedDestinationReturnedCount != 1u)
        {
            Fail(std::format(L"Native Move did not consume its exact overwrite receipt: hr=0x{:08X} returned={}.",
                             static_cast<unsigned long>(completed->second.hr),
                             completed->second.conflictExpectedDestinationReturnedCount));
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase9_ConflictPrompt_ApplyToAllUiCache);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase9_ConflictPrompt_ApplyToAllUiCache:
{
    using Task                                   = FolderWindow::FileOperationState::Task;
    const ULONGLONG nowTick                      = GetTickCount64();
    constexpr ULONGLONG kPromptHoldMs            = 250ull;
    constexpr uint64_t kMinimumConvergenceWaitUs = 100'000ull;
    constexpr std::array<std::pair<std::wstring_view, size_t>, 4> kFiles{
        std::pair{std::wstring_view{L"a.bin"}, static_cast<size_t>(8ull * 1024ull)},
        std::pair{std::wstring_view{L"b.bin"}, static_cast<size_t>(16ull * 1024ull)},
        std::pair{std::wstring_view{L"c.bin"}, static_cast<size_t>(24ull * 1024ull)},
        std::pair{std::wstring_view{L"d.bin"}, static_cast<size_t>(32ull * 1024ull)},
    };
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        const HWND popup        = state.fileOps ? state.fileOps->GetPopupHwndForSelfTest() : nullptr;
        Task* task              = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const bool promptActive = TryGetConflictPromptCopy(task).has_value();
        Fail(std::format(L"Phase9_ConflictPrompt_ApplyToAllUiCache timed out. stepState={} popup={} taskExists={} promptActive={}",
                         state.stepState,
                         popup != nullptr,
                         task != nullptr,
                         promptActive));
        return true;
    }

    const std::filesystem::path srcDir = state.tempRoot / L"applyall-src";
    const std::filesystem::path dstDir = state.tempRoot / L"applyall-dst";

    if (state.stepState == 0)
    {
        const char* priorConfig = nullptr;
        if (! state.infoLocal || FAILED(state.infoLocal->GetConfiguration(&priorConfig)) || ! priorConfig)
        {
            Fail(L"Apply-to-all: could not snapshot Local configuration.");
            return true;
        }
        state.conflictConvergencePriorLocalConfig = priorConfig;
        BeginSelfTestSharedTransferLimit(state, 4u);
        if (! SetPluginConfiguration(
                state.infoLocal.get(),
                R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve"})json"))
        {
            Fail(L"Apply-to-all: could not configure four per-item workers.");
            return true;
        }
        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstDir))
        {
            Fail(L"Failed to reset applyall-src/applyall-dst directories.");
            return true;
        }

        std::vector<std::filesystem::path> sourceFiles;
        sourceFiles.reserve(kFiles.size());
        for (const auto& [fileName, sourceBytes] : kFiles)
        {
            const std::filesystem::path srcPath = srcDir / fileName;
            const std::filesystem::path dstPath = dstDir / fileName;
            if (! WriteTestFile(srcPath, sourceBytes) || ! WriteTestFile(dstPath, 1024))
            {
                Fail(L"Failed to write apply-to-all cache test files.");
                return true;
            }

            sourceFiles.push_back(srcPath);
        }

        auto& convergenceGate = FolderWindowFileOperationsStateInternal::g_fileOpsConflictConvergenceItemPausePoint;
        if (! convergenceGate.ArmForSource((srcDir / L"b.bin").native()))
        {
            Fail(L"Apply-to-all: could not arm source-scoped convergence gate.");
            return true;
        }
        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 sourceFiles,
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start apply-to-all cache copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1 || state.stepState == 4)
    {
        Task* task = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        if (! task)
        {
            return false;
        }

        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }
        if (! prompt->sourceMetadata.available || ! prompt->destinationMetadata.available)
        {
            return false;
        }

        if (prompt->bucket != Task::ConflictBucket::RegularFileExists)
        {
            Fail(L"Expected Exists conflict bucket for Apply-to-all cache prompt.");
            return true;
        }

        if (! PromptHasAction(prompt.value(), Task::ConflictAction::Overwrite))
        {
            Fail(L"Expected Overwrite action for Apply-to-all cache prompt.");
            return true;
        }

        if (state.stepState == 1)
        {
            auto& gate = FolderWindowFileOperationsStateInternal::g_fileOpsConflictConvergenceItemPausePoint;
            if (gate.HasTimedOut())
            {
                Fail(L"Apply-to-all: source-scoped convergence gate timed out.");
                return true;
            }
            if (! gate.HasEnteredForTask(state.taskA.value()))
                return false;
            if (task->_effectiveConcurrencyBudget.load(std::memory_order_acquire) < 2u)
            {
                Fail(L"Apply-to-all: fewer than two per-item workers were admitted.");
                return true;
            }
            task->_dbgConflictWaitBeforeSleepReached.store(false, std::memory_order_release);
            gate.Release();
            AppendLog(L"Apply-to-all: held source entered; releasing it toward the active conflict checkpoint.");
            state.stepState = 4;
            return false;
        }
        if (! task->_dbgConflictWaitBeforeSleepReached.load(std::memory_order_acquire))
            return false;
        if (state.markerTick == 0)
        {
            AppendLog(L"Apply-to-all: non-owner conflict wait observed; starting prompt hold.");
            state.markerTick = nowTick;
            return false;
        }

        if ((nowTick - state.markerTick) < kPromptHoldMs)
        {
            return false;
        }

        const HWND popup = state.fileOps ? state.fileOps->GetPopupHwndForSelfTest() : nullptr;
        if (! popup)
        {
            return false;
        }

        FileOperationsPopupInternal::PopupSelfTestInvoke toggle{};
        toggle.kind   = FileOperationsPopupInternal::PopupHitTest::Kind::TaskConflictToggleApplyToAll;
        toggle.taskId = state.taskA.value();
        if (! InvokePopupSelfTest(popup, toggle))
        {
            Fail(L"Failed to invoke apply-to-all toggle via popup self-test message.");
            return true;
        }

        FileOperationsPopupInternal::PopupSelfTestInvoke click{};
        click.kind   = FileOperationsPopupInternal::PopupHitTest::Kind::TaskConflictAction;
        click.taskId = state.taskA.value();
        click.data   = static_cast<uint32_t>(Task::ConflictAction::Overwrite);
        if (! InvokePopupSelfTest(popup, click))
        {
            Fail(L"Failed to invoke overwrite via popup self-test message.");
            return true;
        }

        state.markerTick = 0;
        state.stepState  = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        Task* task = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        if (! task)
        {
            state.stepState = 3;
            return false;
        }

        // Wait for the first prompt to clear before treating any later prompt as a "second prompt".
        if (TryGetConflictPromptCopy(task).has_value())
        {
            return false;
        }

        state.stepState = 3;
        return false;
    }

    if (state.stepState == 3)
    {
        Task* task = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        if (TryGetConflictPromptCopy(task).has_value())
        {
            // Apply-to-all should have cached the resolution and avoided a second prompt for the same bucket.
            if (task)
            {
                task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Cancel, false);
            }
            Fail(L"Unexpected second conflict prompt after Apply-to-all overwrite.");
            return true;
        }

        const auto it = state.completedTasks.find(state.taskA.value());
        if (it == state.completedTasks.end())
        {
            return false;
        }

        if (FAILED(it->second.hr))
        {
            Fail(std::format(L"Apply-to-all cache task failed: 0x{:08X}.", static_cast<unsigned long>(it->second.hr)));
            return true;
        }

        const CompletedTaskInfo& completion = it->second;
        if (completion.conflictPromptCount != 1u)
        {
            Fail(std::format(L"Apply-to-all: expected one prompt, saw {}.", completion.conflictPromptCount));
            return true;
        }

        if (completion.conflictConvergenceWaitUs < kMinimumConvergenceWaitUs)
        {
            Fail(std::format(
                L"Apply-to-all: conflict convergence wait too small: {}us threshold={}us.", completion.conflictConvergenceWaitUs, kMinimumConvergenceWaitUs));
            return true;
        }

        const std::wstring perfDetail = std::format(L"fileCount={} promptHoldMs={} promptCount={} conflictWaitUs={}",
                                                    kFiles.size(),
                                                    kPromptHoldMs,
                                                    completion.conflictPromptCount,
                                                    completion.conflictWaitUs);
        Debug::Perf::Emit(L"FileOps.SelfTest.ConflictApplyToAllConvergenceWait",
                          perfDetail,
                          completion.conflictConvergenceWaitUs,
                          completion.conflictPromptCount,
                          static_cast<uint64_t>(kFiles.size()),
                          S_OK);

        std::error_code ec;
        for (const auto& [fileName, sourceBytes] : kFiles)
        {
            const auto size = std::filesystem::file_size(dstDir / fileName, ec);
            if (ec || size != sourceBytes)
            {
                Fail(std::format(L"Apply-to-all: destination file {} has incorrect size after overwrite.", fileName));
                return true;
            }
            ec.clear();
        }

        if (! SetPluginConfiguration(state.infoLocal.get(), state.conflictConvergencePriorLocalConfig))
        {
            Fail(L"Apply-to-all: could not restore Local configuration.");
            return true;
        }
        state.conflictConvergencePriorLocalConfig.clear();
        RestoreSelfTestSharedTransferLimit(state);
        NextStep(state, SelfTestState::Step::Phase9_ConflictPrompt_KeepBothNestedCacheEligibility);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase9_ConflictPrompt_KeepBothNestedCacheEligibility:
{
    using Task = FolderWindow::FileOperationState::Task;
    struct Scenario final
    {
        FileSystemOperation operation;
        unsigned int concurrency;
        std::wstring_view label;
    };
    constexpr std::array<Scenario, 4> kScenarios{{
        {FILESYSTEM_COPY, 1u, L"copy-sequential"},
        {FILESYSTEM_COPY, 2u, L"copy-parallel"},
        {FILESYSTEM_MOVE, 1u, L"move-sequential"},
        {FILESYSTEM_MOVE, 2u, L"move-parallel"},
    }};
    constexpr uint64_t kPrimeSourceBytes          = 2u * 1024u;
    constexpr uint64_t kPrimeDestinationBytes     = 4u * 1024u;
    constexpr uint64_t kCollisionSourceBytes      = 3u * 1024u;
    constexpr uint64_t kCollisionDestinationBytes = 8u * 1024u;
    constexpr uint64_t kMovedSiblingBytes         = 6u * 1024u;

    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 180'000ull))
    {
        ReleaseFileOpsKeepBothNestedConflictPauseForSelfTest();
        Fail(std::format(
            L"Phase9_ConflictPrompt_KeepBothNestedCacheEligibility timed out in scenario {} at state {}.", state.keepBothNestedScenarioIndex, state.stepState));
        return true;
    }

    if (state.keepBothNestedScenarioIndex >= kScenarios.size())
    {
        ReleaseFileOpsKeepBothNestedConflictPauseForSelfTest();
        SetFileOpsKeepBothNestedConflictPauseForSelfTest(false);
        if (! state.localConfigOriginal.empty() && ! SetPluginConfiguration(state.infoLocal.get(), state.localConfigOriginal))
        {
            Fail(L"Failed to restore local plugin configuration after cached Keep Both eligibility validation.");
            return true;
        }
        state.keepBothNestedScenarioIndex = 0u;
        NextStep(state, SelfTestState::Step::Phase9_ConflictPrompt_TypeMismatchNoOverwrite);
        return false;
    }

    const Scenario& scenario                            = kScenarios[state.keepBothNestedScenarioIndex];
    const std::filesystem::path scenarioRoot            = state.tempRoot / L"keepboth-nested-cache" / scenario.label;
    const std::filesystem::path sourceRoot              = scenarioRoot / L"src";
    const std::filesystem::path destinationRoot         = scenarioRoot / L"dst";
    const std::filesystem::path sourcePrime             = sourceRoot / L"prime.bin";
    const std::filesystem::path destinationPrime        = destinationRoot / L"prime.bin";
    const std::filesystem::path destinationPrimeSibling = destinationRoot / L"prime (2).bin";
    const std::filesystem::path sourceTree              = sourceRoot / L"tree";
    const std::filesystem::path destinationTree         = destinationRoot / L"tree";
    const std::filesystem::path retriedDestinationTree  = destinationRoot / L"tree (2)";
    const std::filesystem::path sourceMovedSibling      = sourceTree / L"a-moved.bin";
    const std::filesystem::path destinationMovedSibling = destinationTree / L"a-moved.bin";
    const std::filesystem::path sourceCollision         = sourceTree / L"z-collision.bin";
    const std::filesystem::path destinationCollision    = destinationTree / L"z-collision.bin";

    if (state.stepState == 0)
    {
        if (FileOperations::IsProviderKeepBothDestinationEligible(false, destinationCollision.wstring(), destinationTree.wstring()) ||
            ! FileOperations::IsProviderKeepBothDestinationEligible(false, destinationTree.wstring(), destinationTree.wstring()) ||
            ! FileOperations::IsProviderKeepBothDestinationEligible(true, destinationCollision.wstring(), destinationTree.wstring()))
        {
            Fail(L"Keep Both eligibility must withhold non-Local nested conflicts, permit a non-Local selected-root retry, and permit Local nested execution.");
            return true;
        }

        const std::string config = std::format(
            R"json({{"concurrencyMode":"manual","copyMoveMaxConcurrency":{},"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048,"reparsePointPolicy":"preserve","searchBackendPreference":"auto","searchMaxDirectoryWalkers":4}})json",
            scenario.concurrency);
        if (! SetPluginConfiguration(state.infoLocal.get(), config))
        {
            Fail(std::format(L"Failed to configure local concurrency for cached Keep Both scenario {}.", scenario.label));
            return true;
        }

        if (! RecreateEmptyDirectory(sourceRoot) || ! RecreateEmptyDirectory(destinationRoot) || ! SelfTest::EnsureDirectory(sourceTree) ||
            ! SelfTest::EnsureDirectory(destinationTree) || ! WriteTestFile(sourcePrime, kPrimeSourceBytes) ||
            ! WriteTestFile(destinationPrime, kPrimeDestinationBytes) || ! WriteTestFile(sourceMovedSibling, kMovedSiblingBytes) ||
            ! WriteTestFile(sourceCollision, kCollisionSourceBytes) || ! WriteTestFile(destinationCollision, kCollisionDestinationBytes))
        {
            Fail(std::format(L"Failed to seed cached Keep Both scenario {}.", scenario.label));
            return true;
        }

        SetFileOpsKeepBothNestedConflictPauseForSelfTest(true);
        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 scenario.operation,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {sourcePrime, sourceTree},
                                                                 destinationRoot,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            ReleaseFileOpsKeepBothNestedConflictPauseForSelfTest();
            Fail(std::format(L"Failed to start cached Keep Both scenario {}.", scenario.label));
            return true;
        }

        state.keepBothNestedScenarioStartTick = nowTick;
        state.stepState                       = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }
        if (! OrdinalString::EqualsNoCasePath(std::filesystem::path(prompt->destinationPath), destinationPrime))
        {
            ReleaseFileOpsKeepBothNestedConflictPauseForSelfTest();
            Fail(std::format(
                L"Cached Keep Both scenario {} did not prompt for the top-level priming collision first: {}.", scenario.label, prompt->destinationPath));
            return true;
        }
        if (prompt->bucket != Task::ConflictBucket::RegularFileExists || ! PromptHasAction(prompt.value(), Task::ConflictAction::KeepBoth))
        {
            ReleaseFileOpsKeepBothNestedConflictPauseForSelfTest();
            Fail(std::format(L"Cached Keep Both scenario {} did not offer Keep Both for the top-level Exists collision.", scenario.label));
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::KeepBoth, true);
        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        Task* task = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        // The submitted prime decision may still be visible. Wait for the nested worker's
        // handshake, not for any active prompt, before releasing this pause.
        if (! task || ! HasFileOpsKeepBothNestedConflictPauseEnteredForSelfTest())
        {
            return false;
        }
        const bool siblingCommitted = FileSizeEquals(destinationMovedSibling, kMovedSiblingBytes);
        // Serial coverage retains the partial-tree witness. Parallel completion order is
        // unconstrained: the collision may own the provider callback lock before the sibling
        // finishes. Waiting for that sibling here would deadlock its progress callbacks.
        // State 4 verifies its bytes and disposition after the task's completion join.
        if (scenario.concurrency == 1u && ! siblingCommitted)
        {
            ReleaseFileOpsKeepBothNestedConflictPauseForSelfTest();
            Fail(std::format(L"Cached Keep Both scenario {} reached the nested collision before copying/moving its earlier sibling.", scenario.label));
            return true;
        }
        AppendLog(std::format(L"Cached Keep Both scenario {}: nested pause entered; sibling committed before collision={}", scenario.label, siblingCommitted));
        Debug::Perf::Emit(L"FileOps.SelfTest.KeepBothSiblingOrder", scenario.label, 0u, scenario.concurrency, siblingCommitted ? 1u : 0u, S_OK);

        ReleaseFileOpsKeepBothNestedConflictPauseForSelfTest();
        state.stepState = 3;
        return false;
    }

    if (state.stepState == 3)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            if (state.completedTasks.contains(state.taskA.value()))
            {
                Fail(std::format(L"Cached Keep Both scenario {} completed without prompting for the independently decided nested collision.", scenario.label));
                return true;
            }
            return false;
        }

        if (! OrdinalString::EqualsNoCasePath(std::filesystem::path(prompt->destinationPath), destinationCollision) ||
            prompt->bucket != Task::ConflictBucket::RegularFileExists || ! PromptHasAction(prompt.value(), Task::ConflictAction::KeepBoth) ||
            ! PromptHasAction(prompt.value(), Task::ConflictAction::Skip))
        {
            Fail(std::format(L"Cached Keep Both scenario {} did not expose an explicit nested Keep Both choice after withholding the top-level cached grant.",
                             scenario.label));
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Skip, false);
        state.stepState = 4;
        return false;
    }

    if (state.stepState == 4)
    {
        const auto completed = state.completedTasks.find(state.taskA.value());
        if (completed == state.completedTasks.end())
        {
            return false;
        }

        const HRESULT expectedHr = S_FALSE;
        if (completed->second.hr != expectedHr || completed->second.conflictPromptCount != 2u)
        {
            const auto statusAt = [&](size_t index) noexcept -> HRESULT
            {
                return index < completed->second.sourceItemStatuses.size() && completed->second.sourceItemStatuses[index].has_value()
                           ? completed->second.sourceItemStatuses[index].value()
                           : E_PENDING;
            };
            const auto resultStatusAt = [&](size_t index) noexcept -> HRESULT
            {
                return index < completed->second.sourceItemResults.size() && completed->second.sourceItemResults[index].has_value()
                           ? completed->second.sourceItemResults[index].value().status
                           : E_PENDING;
            };
            Fail(std::format(L"Cached Keep Both scenario {} expected two prompts and intentional-Skip S_FALSE (0x{:08X}); prompts={} hr=0x{:08X} "
                             L"itemStatuses=[0x{:08X},0x{:08X}] typedStatuses=[0x{:08X},0x{:08X}].",
                             scenario.label,
                             static_cast<unsigned long>(expectedHr),
                             completed->second.conflictPromptCount,
                             static_cast<unsigned long>(completed->second.hr),
                             static_cast<unsigned long>(statusAt(0u)),
                             static_cast<unsigned long>(statusAt(1u)),
                             static_cast<unsigned long>(resultStatusAt(0u)),
                             static_cast<unsigned long>(resultStatusAt(1u))));
            return true;
        }

        if (completed->second.sourceItemResults.size() != 2u || ! completed->second.sourceItemResults[0].has_value() ||
            ! completed->second.sourceItemResults[1].has_value() ||
            completed->second.sourceItemResults[0]->completion != FileOperations::ItemCompletion::Completed ||
            completed->second.sourceItemResults[1]->completion != FileOperations::ItemCompletion::Skipped ||
            completed->second.sourceItemResults[1]->sourceDisposition != FileOperations::SourceDisposition::Retained)
        {
            Fail(std::format(L"Cached Keep Both scenario {} did not preserve Completed + Skipped/Retained typed item axes.", scenario.label));
            return true;
        }

        const bool isMove                        = scenario.operation == FILESYSTEM_MOVE;
        const DWORD sourcePrimeAttributes        = GetFileAttributesW(sourcePrime.c_str());
        const DWORD sourceMovedSiblingAttributes = GetFileAttributesW(sourceMovedSibling.c_str());
        const DWORD retriedTreeAttributes        = GetFileAttributesW(retriedDestinationTree.c_str());
        if (! FileSizeEquals(destinationPrime, kPrimeDestinationBytes) || ! FileSizeEquals(destinationPrimeSibling, kPrimeSourceBytes) ||
            ! FileSizeEquals(destinationCollision, kCollisionDestinationBytes) || ! FileSizeEquals(sourceCollision, kCollisionSourceBytes) ||
            ! FileSizeEquals(destinationMovedSibling, kMovedSiblingBytes) || retriedTreeAttributes != INVALID_FILE_ATTRIBUTES ||
            (isMove && (sourcePrimeAttributes != INVALID_FILE_ATTRIBUTES || sourceMovedSiblingAttributes != INVALID_FILE_ATTRIBUTES)) ||
            (! isMove && (! FileSizeEquals(sourcePrime, kPrimeSourceBytes) || ! FileSizeEquals(sourceMovedSibling, kMovedSiblingBytes))))
        {
            Fail(std::format(L"Cached Keep Both scenario {} split, duplicated, or mutated the source/destination tree.", scenario.label));
            return true;
        }

        const uint64_t durationUs = nowTick >= state.keepBothNestedScenarioStartTick ? (nowTick - state.keepBothNestedScenarioStartTick) * 1000ull : 0ull;
        Debug::Perf::Emit(
            L"FileOps.SelfTest.KeepBothNestedCacheEligibilityUs",
            std::format(L"operation={} concurrency={} prompts=2", scenario.operation == FILESYSTEM_MOVE ? L"move" : L"copy", scenario.concurrency),
            durationUs,
            scenario.concurrency,
            completed->second.conflictPromptCount,
            S_OK);

        state.taskA.reset();
        ++state.keepBothNestedScenarioIndex;
        state.stepState = 0;
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase9_ConflictPrompt_TypeMismatchNoOverwrite:
{
    using Task              = FolderWindow::FileOperationState::Task;
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(L"Phase9_ConflictPrompt_TypeMismatchNoOverwrite timed out.");
        return true;
    }

    const std::filesystem::path srcDir  = state.tempRoot / L"overwritecap-src";
    const std::filesystem::path srcFile = srcDir / L"stuck.bin";
    const std::wstring dummyRoot        = L"/overwritecap";
    const std::wstring dummyConflictDir = L"/overwritecap/stuck.bin";

    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(srcDir))
        {
            Fail(L"Failed to reset overwritecap-src directory.");
            return true;
        }

        if (! WriteTestFile(srcFile, 4096))
        {
            Fail(L"Failed to write overwritecap source file.");
            return true;
        }

        if (! EnsureDummyFolderExists(state.fsDummy.get(), dummyRoot) || ! EnsureDummyFolderExists(state.fsDummy.get(), dummyConflictDir))
        {
            Fail(L"Failed to prepare dummy destination conflict folder for overwrite-cap test.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {srcFile},
                                                                 std::filesystem::path(dummyRoot),
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem,
                                                                 false,
                                                                 state.fsDummy);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start overwrite-cap copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }

        if (prompt->bucket != Task::ConflictBucket::TypeMismatch)
        {
            Fail(L"Expected TypeMismatch conflict bucket for the file-on-folder destination.");
            return true;
        }

        if (PromptHasAction(prompt.value(), Task::ConflictAction::Overwrite) || ! PromptHasAction(prompt.value(), Task::ConflictAction::KeepBoth) ||
            ! PromptHasAction(prompt.value(), Task::ConflictAction::Skip) || PromptHasAction(prompt.value(), Task::ConflictAction::SkipAll) ||
            ! prompt->applyToAllEligible)
        {
            Fail(L"A file-on-folder type mismatch must offer Keep both, Skip and the single repeat control.");
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Skip, false);
        state.stepState = 4;
        return false;
    }

    if (state.stepState == 4)
    {
        const auto it = state.completedTasks.find(state.taskA.value());
        if (it == state.completedTasks.end())
        {
            return false;
        }

        const HRESULT expectedHr = S_FALSE;
        if (it->second.hr != expectedHr)
        {
            Fail(std::format(L"Expected type-mismatch Skip to return S_FALSE (0x{:08X}), got 0x{:08X}.",
                             static_cast<unsigned long>(expectedHr),
                             static_cast<unsigned long>(it->second.hr)));
            return true;
        }

        wil::com_ptr<IFileSystemIO> dummyIo;
        if (FAILED(state.fsDummy->QueryInterface(IID_PPV_ARGS(dummyIo.addressof()))) || ! dummyIo)
        {
            Fail(L"Dummy filesystem does not support IFileSystemIO for overwrite-cap validation.");
            return true;
        }

        unsigned long attrs = 0;
        if (FAILED(dummyIo->GetAttributes(dummyConflictDir.c_str(), &attrs)) || (attrs & FILE_ATTRIBUTE_DIRECTORY) == 0)
        {
            Fail(L"Overwrite-cap: destination conflict directory was unexpectedly replaced.");
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase9_ConflictPrompt_LocalFileOntoDirectory);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase9_ConflictPrompt_LocalFileOntoDirectory:
{
    using Task              = FolderWindow::FileOperationState::Task;
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(std::format(L"Phase9_ConflictPrompt_LocalFileOntoDirectory timed out at state {}.", state.stepState));
        return true;
    }

    const std::filesystem::path srcDir                        = state.tempRoot / L"local-file-dir-conflict-src";
    const std::filesystem::path dstDir                        = state.tempRoot / L"local-file-dir-conflict-dst";
    const std::filesystem::path srcFile                       = srcDir / L"stuck.bin";
    const std::filesystem::path dstConflictDirectory          = dstDir / L"stuck.bin";
    const std::filesystem::path srcLinkConflict               = srcDir / L"occupied-link.bin";
    const std::filesystem::path dstConflictLink               = dstDir / L"occupied-link.bin";
    const std::filesystem::path destinationLinkTarget         = state.tempRoot / L"local-destination-link-target";
    const std::filesystem::path sourceFolderConflict          = srcDir / L"folder-on-file";
    const std::filesystem::path sourceFolderChild             = sourceFolderConflict / L"child.bin";
    const std::filesystem::path destinationFolderConflictFile = dstDir / L"folder-on-file";
    const std::filesystem::path destinationFolderKeepBoth     = dstDir / L"folder-on-file (2)";
    const std::filesystem::path samePaneDirectory             = state.tempRoot / L"same-pane-copy";
    const std::filesystem::path samePaneSource                = samePaneDirectory / L"duplicate.bin";
    const std::filesystem::path samePaneSibling               = samePaneDirectory / L"duplicate (2).bin";

    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstDir) || ! WriteTestFile(srcFile, 4096))
        {
            Fail(L"Failed to prepare local file-on-directory conflict inputs.");
            return true;
        }

        std::error_code createEc;
        if (! std::filesystem::create_directory(dstConflictDirectory, createEc) || createEc)
        {
            Fail(L"Failed to create the local destination conflict directory.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {srcFile},
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start the local file-on-directory conflict task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value() || ! prompt->sourceMetadata.available || ! prompt->destinationMetadata.available)
        {
            return false;
        }

        if (prompt->bucket != Task::ConflictBucket::TypeMismatch || prompt->sourceMetadata.isDirectory || ! prompt->destinationMetadata.isDirectory)
        {
            Fail(L"Local file-on-directory conflict metadata did not describe the expected collision.");
            return true;
        }
        if (PromptHasAction(prompt.value(), Task::ConflictAction::Overwrite))
        {
            Fail(L"Local file-on-directory conflict must not offer Overwrite after metadata resolves.");
            return true;
        }
        if (! PromptHasAction(prompt.value(), Task::ConflictAction::KeepBoth) || ! PromptHasAction(prompt.value(), Task::ConflictAction::Skip) ||
            PromptHasAction(prompt.value(), Task::ConflictAction::SkipAll) || ! prompt->applyToAllEligible)
        {
            Fail(L"Local file-on-directory conflict must offer Keep both, Skip and the scoped Apply to all checkbox.");
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Skip, false);
        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        const auto completed = state.completedTasks.find(state.taskA.value());
        if (completed == state.completedTasks.end())
        {
            return false;
        }

        const HRESULT expectedHr = S_FALSE;
        if (completed->second.hr != expectedHr || completed->second.conflictPromptCount != 1u)
        {
            Fail(std::format(L"Local file-on-directory Skip expected one prompt and 0x{:08X}; prompts={} hr=0x{:08X}.",
                             static_cast<unsigned long>(expectedHr),
                             completed->second.conflictPromptCount,
                             static_cast<unsigned long>(completed->second.hr)));
            return true;
        }

        const DWORD sourceAttributes      = GetFileAttributesW(srcFile.c_str());
        const DWORD destinationAttributes = GetFileAttributesW(dstConflictDirectory.c_str());
        if (sourceAttributes == INVALID_FILE_ATTRIBUTES || (sourceAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0 ||
            destinationAttributes == INVALID_FILE_ATTRIBUTES || (destinationAttributes & FILE_ATTRIBUTE_DIRECTORY) == 0)
        {
            Fail(L"Local file-on-directory Skip changed the source file or destination directory.");
            return true;
        }

        if (! SelfTest::EnsureDirectory(sourceFolderConflict) || ! WriteTestFile(sourceFolderChild, 2048) ||
            ! WriteTestFile(destinationFolderConflictFile, 512))
        {
            Fail(L"Failed to prepare the local folder-on-file conflict scenario.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {sourceFolderConflict},
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start the local folder-on-file conflict task.");
            return true;
        }

        state.stepState = 3;
        return false;
    }

    if (state.stepState == 3)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            if (state.completedTasks.contains(state.taskA.value()))
            {
                Fail(L"Local folder-on-file Copy completed without the required TypeMismatch prompt.");
                return true;
            }
            return false;
        }
        if (prompt->bucket != Task::ConflictBucket::TypeMismatch || ! PromptHasAction(prompt.value(), Task::ConflictAction::KeepBoth) ||
            PromptHasAction(prompt.value(), Task::ConflictAction::Overwrite))
        {
            Fail(L"Local folder-on-file Copy must expose TypeMismatch with Keep Both and never Overwrite.");
            return true;
        }
        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::KeepBoth, false);
        state.stepState = 4;
        return false;
    }

    if (state.stepState == 4)
    {
        const auto completed = state.completedTasks.find(state.taskA.value());
        if (completed == state.completedTasks.end())
        {
            return false;
        }
        if (FAILED(completed->second.hr) || ! FileSizeEquals(destinationFolderConflictFile, 512) ||
            ! FileSizeEquals(destinationFolderKeepBoth / L"child.bin", 2048))
        {
            Fail(std::format(L"Local folder-on-file Keep Both did not preserve the file and publish a sibling directory: 0x{:08X}.",
                             static_cast<unsigned long>(completed->second.hr)));
            return true;
        }

        if (! RecreateEmptyDirectory(destinationLinkTarget) || ! WriteTestFile(destinationLinkTarget / L"keep.bin", 1024) ||
            ! WriteTestFile(srcLinkConflict, 4096) || ! TryCreateJunction(dstConflictLink, destinationLinkTarget))
        {
            Fail(L"Failed to prepare the destination-link conflict scenario.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {srcLinkConflict},
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start the destination-link conflict task.");
            return true;
        }

        state.stepState = 5;
        return false;
    }

    if (state.stepState == 5)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            const auto completed = state.taskA.has_value() ? state.completedTasks.find(state.taskA.value()) : state.completedTasks.end();
            if (completed != state.completedTasks.end())
            {
                Fail(std::format(L"Destination-link task completed without the required typed prompt: 0x{:08X}.",
                                 static_cast<unsigned long>(completed->second.hr)));
                return true;
            }
            return false;
        }
        if (! prompt->destinationMetadata.available)
        {
            Fail(std::format(L"Destination-link prompt published without destination metadata; bucket={} status=0x{:08X}.",
                             static_cast<int>(prompt->bucket),
                             static_cast<unsigned long>(prompt->status)));
            return true;
        }

        if (prompt->bucket != Task::ConflictBucket::DestinationLink || ! prompt->destinationMetadata.isLink ||
            ! PromptHasAction(prompt.value(), Task::ConflictAction::ReplaceLink) || ! PromptHasAction(prompt.value(), Task::ConflictAction::KeepBoth) ||
            ! PromptHasAction(prompt.value(), Task::ConflictAction::Skip) || PromptHasAction(prompt.value(), Task::ConflictAction::SkipAll) ||
            PromptHasAction(prompt.value(), Task::ConflictAction::Overwrite) || ! prompt->applyToAllEligible ||
            prompt->destinationMetadata.linkKind != Task::ConflictLinkKind::Junction)
        {
            Fail(L"Destination-link conflict must offer Replace link, Keep both and Skip, with its checkbox scoped to junctions.");
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Skip, false);
        state.stepState = 6;
        return false;
    }

    if (state.stepState == 6)
    {
        const auto completed = state.completedTasks.find(state.taskA.value());
        if (completed == state.completedTasks.end())
        {
            return false;
        }

        const HRESULT expectedHr = S_FALSE;
        if (completed->second.hr != expectedHr || completed->second.conflictPromptCount != 1u)
        {
            Fail(std::format(L"Destination-link Skip expected one prompt and 0x{:08X}; prompts={} hr=0x{:08X}.",
                             static_cast<unsigned long>(expectedHr),
                             completed->second.conflictPromptCount,
                             static_cast<unsigned long>(completed->second.hr)));
            return true;
        }

        const auto linkTarget = TryGetDirectoryReparseTargetAbsolute(dstConflictLink);
        std::error_code ec;
        if (! linkTarget.has_value() || NormalizePathForCompare(linkTarget.value()) != NormalizePathForCompare(destinationLinkTarget.wstring()) ||
            ! std::filesystem::exists(destinationLinkTarget / L"keep.bin", ec) || ec || ! std::filesystem::exists(srcLinkConflict, ec) || ec)
        {
            Fail(L"Destination-link Skip changed the source file, link object, or link target.");
            return true;
        }

        state.taskA = StartFileOperationAndGetId(state.fileOps,
                                                 FILESYSTEM_COPY,
                                                 FolderWindow::Pane::Left,
                                                 FolderWindow::Pane::Right,
                                                 state.fsLocal,
                                                 {srcLinkConflict},
                                                 dstDir,
                                                 static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE),
                                                 false,
                                                 0,
                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to restart the destination-link conflict for exact Replace link consumption.");
            return true;
        }
        state.stepState = 61;
        return false;
    }

    if (state.stepState == 61)
    {
        Task* task        = state.fileOps && state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            if (state.taskA.has_value() && state.completedTasks.contains(state.taskA.value()))
            {
                Fail(L"Destination-link replacement task completed without the exact Replace link prompt.");
                return true;
            }
            return false;
        }
        if (prompt->bucket != Task::ConflictBucket::DestinationLink || ! PromptHasAction(prompt.value(), Task::ConflictAction::ReplaceLink) ||
            ! prompt->destinationMetadata.objectKindKnown || ! prompt->destinationMetadata.isLink)
        {
            Fail(L"File-on-directory-link must offer a consumable exact Replace link action only after authoritative kind resolution.");
            return true;
        }
        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::ReplaceLink, false);
        state.stepState = 62;
        return false;
    }

    if (state.stepState == 62)
    {
        const auto completed = state.taskA.has_value() ? state.completedTasks.find(state.taskA.value()) : state.completedTasks.end();
        if (completed == state.completedTasks.end())
        {
            return false;
        }
        const DWORD replacedAttributes = GetFileAttributesW(dstConflictLink.c_str());
        if (FAILED(completed->second.hr) || replacedAttributes == INVALID_FILE_ATTRIBUTES ||
            (replacedAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0u || ! FileSizeEquals(dstConflictLink, 4096u) ||
            ! FileSizeEquals(srcLinkConflict, 4096u) || ! FileSizeEquals(destinationLinkTarget / L"keep.bin", 1024u))
        {
            Fail(std::format(L"Exact Replace link did not replace only the link object while preserving its target (hr=0x{0:08X}).",
                             static_cast<unsigned long>(completed->second.hr)));
            return true;
        }

        if (! RecreateEmptyDirectory(samePaneDirectory) || ! WriteTestFile(samePaneSource, 3072))
        {
            Fail(L"Failed to prepare the same-pane Copy scenario.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Left,
                                                                 state.fsLocal,
                                                                 {samePaneSource},
                                                                 samePaneDirectory,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Same-pane Copy was rejected instead of selecting a Keep Both sibling.");
            return true;
        }

        state.stepState = 7;
        return false;
    }

    if (state.stepState == 7)
    {
        const auto completed = state.completedTasks.find(state.taskA.value());
        if (completed == state.completedTasks.end())
        {
            return false;
        }
        if (FAILED(completed->second.hr) || ! FilesEqualBytes(samePaneSource, samePaneSibling))
        {
            Fail(std::format(L"Same-pane Copy did not publish an equal Keep Both sibling: 0x{:08X}.", static_cast<unsigned long>(completed->second.hr)));
            return true;
        }

        const std::optional<std::uint64_t> moveTask = StartFileOperationAndGetId(state.fileOps,
                                                                                 FILESYSTEM_MOVE,
                                                                                 FolderWindow::Pane::Left,
                                                                                 FolderWindow::Pane::Left,
                                                                                 state.fsLocal,
                                                                                 {samePaneSource},
                                                                                 samePaneDirectory,
                                                                                 static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE),
                                                                                 false,
                                                                                 0,
                                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (moveTask.has_value() || ! std::filesystem::exists(samePaneSource))
        {
            Fail(L"Same-folder Move must be rejected before task publication and leave the source unchanged.");
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase9_ConflictPrompt_SkipApplyToAll);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase9_ConflictPrompt_SkipApplyToAll:
{
    using Task              = FolderWindow::FileOperationState::Task;
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(L"Phase9_ConflictPrompt_SkipApplyToAll timed out.");
        return true;
    }

    const std::filesystem::path srcDir = state.tempRoot / L"skipall-src";
    const std::filesystem::path dstDir = state.tempRoot / L"skipall-dst";
    const std::filesystem::path srcA   = srcDir / L"a.bin";
    const std::filesystem::path srcB   = srcDir / L"b.bin";
    const std::filesystem::path dstA   = dstDir / L"a.bin";
    const std::filesystem::path dstB   = dstDir / L"b.bin";

    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstDir))
        {
            Fail(L"Failed to reset skipall-src/skipall-dst directories.");
            return true;
        }

        if (! WriteTestFile(srcA, 1024) || ! WriteTestFile(srcB, 2048) || ! WriteTestFile(dstA, 4096) || ! WriteTestFile(dstB, 4096))
        {
            Fail(L"Failed to write skip-all conflict test files.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {srcA, srcB},
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start skip-all copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        Task* task        = state.fileOps ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }

        if (prompt->bucket != Task::ConflictBucket::RegularFileExists)
        {
            Fail(L"Expected Exists conflict bucket for Skip + All similar prompt.");
            return true;
        }

        if (! prompt->applyToAllEligible || ! PromptHasAction(prompt.value(), Task::ConflictAction::Skip) ||
            PromptHasAction(prompt.value(), Task::ConflictAction::SkipAll))
        {
            Fail(L"The reusable file collision must present Skip and one Apply to all checkbox.");
            return true;
        }

        task->ToggleConflictApplyToAllChecked(prompt->generation);
        if (! task->SubmitConflictDecision(prompt->generation, Task::ConflictAction::Skip, std::nullopt))
        {
            Fail(L"Ordinary Skip did not accept the checked All similar choice.");
            return true;
        }
        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        const auto it = state.completedTasks.find(state.taskA.value());
        if (it == state.completedTasks.end())
        {
            return false;
        }

        const HRESULT expectedHr = S_FALSE;
        if (it->second.hr != expectedHr)
        {
            Fail(std::format(L"Expected Skip + All similar copy task to return 0x{:08X}, got 0x{:08X}.",
                             static_cast<unsigned long>(expectedHr),
                             static_cast<unsigned long>(it->second.hr)));
            return true;
        }

        if (it->second.conflictPromptCount != 1u)
        {
            Fail(std::format(L"Skip + All-similar expected exactly one prompt, saw {}.", it->second.conflictPromptCount));
            return true;
        }

        std::error_code ec;
        const auto sizeA = std::filesystem::file_size(dstA, ec);
        if (ec || sizeA != 4096u)
        {
            Fail(L"Skip + All similar: destination file A size changed unexpectedly.");
            return true;
        }
        ec.clear();
        const auto sizeB = std::filesystem::file_size(dstB, ec);
        if (ec || sizeB != 4096u)
        {
            Fail(L"Skip + All similar: destination file B size changed unexpectedly.");
            return true;
        }

        NextStep(state, SelfTestState::Step::Phase9_ConflictPrompt_RetryCap);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase9_ConflictPrompt_RetryCap:
{
    using Task              = FolderWindow::FileOperationState::Task;
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(L"Phase9_ConflictPrompt_RetryCap timed out.");
        return true;
    }

    const std::filesystem::path dir  = state.tempRoot / L"retrycap";
    const std::filesystem::path file = dir / L"locked.bin";

    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(dir))
        {
            Fail(L"Failed to reset retrycap directory.");
            return true;
        }

        if (! WriteTestFile(file, 16))
        {
            Fail(L"Failed to write retry-cap test file.");
            return true;
        }

        const DWORD initialAttributes = GetFileAttributesW(file.c_str());
        if (initialAttributes == INVALID_FILE_ATTRIBUTES || ! SetFileAttributesW(file.c_str(), initialAttributes | FILE_ATTRIBUTE_READONLY))
        {
            Fail(L"Failed to mark retry-cap test file read-only.");
            return true;
        }

        auto& preferences                     = EnsureFileOperationsSettingsForSelfTest();
        state.retryCapDiagnosticsInfoOriginal = preferences.diagnosticsInfoEnabled;
        preferences.diagnosticsInfoEnabled    = true;

        // Inject at the exact bound DeleteIfUnchanged boundary. A pathname lock now prevents
        // delete-authority acquisition before execution and therefore cannot exercise the shared
        // conflict prompt without weakening the permanent-delete identity contract. C2: three
        // proved no-commits, each explicit Retry one attempt, then the fourth attempt succeeds.
        SetFileOpsPermanentDeleteKnownNonCommitForSelfTest(HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION), 3u);
        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_DELETE,
                                                                 FolderWindow::Pane::Left,
                                                                 std::nullopt,
                                                                 state.fsLocal,
                                                                 {file},
                                                                 {},
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start retry-cap delete task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        Task* task        = state.fileOps ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }

        if (prompt->bucket != Task::ConflictBucket::SharingViolation)
        {
            Fail(L"Expected SharingViolation conflict bucket for retry-cap prompt.");
            return true;
        }

        if (! PromptHasAction(prompt.value(), Task::ConflictAction::Retry) || prompt->retryFailed)
        {
            Fail(L"Expected Retry action to be offered for first SharingViolation prompt.");
            return true;
        }

        std::vector<FolderWindow::FileOperationState::TaskDiagnosticEntry> diagnostics;
        state.fileOps->CollectDiagnostics(diagnostics);
        const auto liveDiagnostic = std::ranges::find_if(diagnostics,
                                                         [&](const auto& entry) noexcept
        {
            return entry.taskId == state.taskA.value() && entry.category == L"item.conflict.prompt" && entry.conflictPrompt &&
                   entry.conflictPrompt->generation == prompt->generation;
        });
        if (liveDiagnostic == diagnostics.end())
        {
            return false;
        }
        if (liveDiagnostic->severity != FolderWindow::FileOperationState::DiagnosticSeverity::Info)
        {
            Fail(L"Expected the retry-cap question to be recorded as information.");
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Retry, false);
        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        Task* task        = state.fileOps ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }

        if (prompt->bucket != Task::ConflictBucket::SharingViolation)
        {
            Fail(L"Expected SharingViolation conflict bucket for retry-cap prompt.");
            return true;
        }

        if (! prompt->retryFailed)
        {
            // Still draining the first prompt after submitting the retry decision.
            return false;
        }

        // C2: a proved no-commit stays retryable; each click is one attempt.
        if (! PromptHasAction(prompt.value(), Task::ConflictAction::Retry) || prompt->attemptCount != 1u)
        {
            Fail(std::format(L"Expected the second SharingViolation prompt to offer Retry again after one proved no-commit attempt (C2; attempts={}).",
                             prompt->attemptCount));
            return true;
        }

        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Retry, false);
        state.stepState = 5;
        return false;
    }

    if (state.stepState == 5)
    {
        Task* task        = state.fileOps ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }
        if (prompt->attemptCount < 2u)
        {
            // Still draining the second prompt after submitting the retry decision.
            return false;
        }
        if (prompt->bucket != Task::ConflictBucket::SharingViolation || ! PromptHasAction(prompt.value(), Task::ConflictAction::Retry) ||
            prompt->attemptCount != 2u)
        {
            Fail(std::format(L"Expected the third SharingViolation prompt to offer Retry again after two attempts (C2; attempts={}).", prompt->attemptCount));
            return true;
        }
        task->DebugSubmitCurrentConflictDecision(Task::ConflictAction::Retry, false);
        state.stepState = 3;
        return false;
    }

    if (state.stepState == 3)
    {
        const auto it = state.completedTasks.find(state.taskA.value());
        if (it == state.completedTasks.end())
        {
            return false;
        }

        const HRESULT expectedHr = S_OK;
        if (it->second.hr != expectedHr)
        {
            Fail(std::format(L"Expected RetryCap delete task to return 0x{:08X}, got 0x{:08X}.",
                             static_cast<unsigned long>(expectedHr),
                             static_cast<unsigned long>(it->second.hr)));
            return true;
        }
        if (it->second.sourceItemResults.size() != 1u || ! it->second.sourceItemResults.front().has_value() ||
            it->second.sourceItemResults.front()->completion != FileOperations::ItemCompletion::Completed ||
            it->second.sourceItemResults.front()->sourceDisposition != FileOperations::SourceDisposition::Removed ||
            it->second.sourceItemResults.front()->status != S_OK)
        {
            Fail(L"RetryCap delete did not finish as a completed delete after three explicit retries.");
            return true;
        }
        const unsigned long injectedAttempts = TakeFileOpsPermanentDeleteKnownNonCommitAttemptsForSelfTest();
        SetFileOpsPermanentDeleteKnownNonCommitForSelfTest(HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION), 0u);
        if (injectedAttempts != 3u)
        {
            Fail(std::format(L"RetryCap expected exactly three injected no-commit attempts before the real one, got {}.", injectedAttempts));
            return true;
        }

        std::error_code ec;
        if (std::filesystem::exists(file, ec))
        {
            Fail(L"RetryCap: the fourth attempt must have deleted the file.");
            return true;
        }

        EnsureFileOperationsSettingsForSelfTest().diagnosticsInfoEnabled = state.retryCapDiagnosticsInfoOriginal;
        NextStep(state, SelfTestState::Step::Phase9_ConflictPrompt_SkipContinuesDirectoryCopy);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase9_ConflictPrompt_SkipContinuesDirectoryCopy:
{
    using Task              = FolderWindow::FileOperationState::Task;
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 120'000ull))
    {
        Fail(L"Phase9_ConflictPrompt_SkipContinuesDirectoryCopy timed out.");
        return true;
    }

    const std::filesystem::path srcDir          = state.tempRoot / L"skipdir-src";
    const std::filesystem::path dstDir          = state.tempRoot / L"skipdir-dst";
    const std::filesystem::path okFile          = srcDir / L"ok.bin";
    const std::filesystem::path lockedFile      = srcDir / L"locked.bin";
    const std::filesystem::path referenceDir    = state.tempRoot / L"skipdir-reference";
    const std::filesystem::path okReference     = referenceDir / L"ok.bin";
    const std::filesystem::path lockedReference = referenceDir / L"locked.bin";

    if (state.stepState == 0)
    {
        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstDir))
        {
            Fail(L"Failed to reset skipdir-src/skipdir-dst directories.");
            return true;
        }

        if (! RecreateEmptyDirectory(referenceDir) || ! WriteFilledTestFile(okFile, 4096u, 0xA7u) || ! WriteFilledTestFile(lockedFile, 4096u, 0x3Cu) ||
            ! WriteFilledTestFile(okReference, 4096u, 0xA7u) || ! WriteFilledTestFile(lockedReference, 4096u, 0x3Cu) ||
            ! FilesEqualBytes(okFile, okReference) || ! FilesEqualBytes(lockedFile, lockedReference))
        {
            Fail(L"Failed to write skip-continues directory test files.");
            return true;
        }

        if (GetDirectoryEntryCount(state.fsLocal.get(), srcDir.native()) != 2u || GetDirectoryEntryCount(state.fsLocal.get(), referenceDir.native()) != 2u)
        {
            Fail(L"Local Skip fixture has unexpected source/reference members before admission.");
            return true;
        }

        state.lockedFileHandle.reset(CreateFileW(lockedFile.c_str(), GENERIC_READ, 0, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
        if (! state.lockedFileHandle)
        {
            Fail(L"Failed to open exclusive handle for skip-continues directory test file.");
            return true;
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 {srcDir},
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 0,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start skip-continues directory copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    if (state.stepState == 1)
    {
        Task* task        = state.fileOps ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
        const auto prompt = TryGetConflictPromptCopy(task);
        if (! prompt.has_value())
        {
            return false;
        }

        if (prompt->bucket != Task::ConflictBucket::SharingViolation)
        {
            Fail(L"Expected SharingViolation conflict bucket for skip-continues directory copy prompt.");
            return true;
        }

        if (! PromptHasAction(prompt.value(), Task::ConflictAction::Skip))
        {
            Fail(L"Skip action not offered for skip-continues directory copy prompt.");
            return true;
        }

        if (! task->SubmitConflictDecision(prompt.value().generation, Task::ConflictAction::Skip, false))
        {
            Fail(L"Skip-continues directory Copy rejected its current-generation Skip.");
            return true;
        }
        state.stepState = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        const auto it = state.completedTasks.find(state.taskA.value());
        if (it == state.completedTasks.end())
        {
            return false;
        }

        const HRESULT expectedHr = S_FALSE;
        if (it->second.hr != expectedHr)
        {
            Fail(std::format(L"Expected skip-continues directory copy to return 0x{:08X}, got 0x{:08X}.",
                             static_cast<unsigned long>(expectedHr),
                             static_cast<unsigned long>(it->second.hr)));
            return true;
        }

        if (state.fileOps->HasActiveOperations() || state.fileOps->FindTask(state.taskA.value()) || it->second.progressCompletedBytes != 4096u ||
            it->second.conflictPromptCount != 1u)
        {
            Fail(L"Skip-continues directory Copy did not count only the one copied file at its worker quiet point.");
            return true;
        }
        state.lockedFileHandle.reset();

        const std::filesystem::path dstCopiedDir = dstDir / srcDir.filename();

        std::error_code ec;
        const auto okSize = std::filesystem::file_size(dstCopiedDir / okFile.filename(), ec);
        if (ec || okSize != 4096u)
        {
            Fail(L"Skip-continues directory copy did not copy the expected ok.bin file.");
            return true;
        }

        ec.clear();
        const bool lockedExists = std::filesystem::exists(dstCopiedDir / lockedFile.filename(), ec);
        if (ec)
        {
            Fail(L"Skip-continues directory copy destination exists check failed.");
            return true;
        }
        if (lockedExists)
        {
            Fail(L"Skip-continues directory copy unexpectedly created locked.bin at destination.");
            return true;
        }

        if (GetDirectoryEntryCount(state.fsLocal.get(), srcDir.native()) != 2u || GetDirectoryEntryCount(state.fsLocal.get(), referenceDir.native()) != 2u ||
            GetDirectoryEntryCount(state.fsLocal.get(), dstDir.native()) != 1u || GetDirectoryEntryCount(state.fsLocal.get(), dstCopiedDir.native()) != 1u)
        {
            Fail(L"Local Skip changed its closed source/destination/reference inventory or retained a stage sibling.");
            return true;
        }
        for (const auto& directory : std::array{srcDir, referenceDir, dstDir, dstCopiedDir})
        {
            const DWORD attributes = GetFileAttributesW(directory.c_str());
            if (attributes == INVALID_FILE_ATTRIBUTES || (attributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != FILE_ATTRIBUTE_DIRECTORY)
            {
                Fail(L"Local Skip changed a known directory into a missing or reparse object.");
                return true;
            }
        }
        if (! FilesEqualBytes(okFile, okReference) || ! FilesEqualBytes(lockedFile, lockedReference) ||
            ! FilesEqualBytes(dstCopiedDir / okFile.filename(), okReference))
        {
            Fail(L"Skip-continues directory Copy changed a retained source or copied sibling byte.");
            return true;
        }

        wil::com_ptr<IFileSystemIO> localIo;
        if (! state.fsLocal.try_query_to(localIo.put()) || ! localIo)
        {
            Fail(L"Local directory Skip could not acquire Local content IO.");
            return true;
        }
        const std::array sourcePaths{okFile, lockedFile};
        const std::array referencePaths{okReference, lockedReference};
        const std::array<size_t, 2> expectedSizes{{4096u, 4096u}};
        const std::array<unsigned char, 2> expectedValues{{0xA7u, 0x3Cu}};
        for (size_t index = 0u; index < sourcePaths.size(); ++index)
        {
            std::string bytes;
            const std::string seededBytes(expectedSizes[index], static_cast<char>(expectedValues[index]));
            if (! FilesEqualBytes(sourcePaths[index], referencePaths[index]) || ! ReadFileTextFsIo(localIo, sourcePaths[index], bytes) || bytes != seededBytes)
            {
                Fail(L"Local directory Skip changed exact original source/reference bytes.");
                return true;
            }
            Common::Crypto::Blake3Hasher originalHasher;
            originalHasher.Update(std::as_bytes(std::span<const char>(seededBytes.data(), seededBytes.size())));
            Common::Crypto::Blake3Hasher currentHasher;
            currentHasher.Update(std::as_bytes(std::span<const char>(bytes.data(), bytes.size())));
            const auto originalDigest = originalHasher.Finalize();
            const auto currentDigest  = currentHasher.Finalize();
            if (currentDigest != originalDigest)
            {
                Fail(L"Local directory Skip changed canonical source BLAKE3.");
                return true;
            }
            AppendLog(std::format(L"Local directory Skip phase={} path={} bytes={} original BLAKE3={} observed BLAKE3={}",
                                  L"after-completion",
                                  sourcePaths[index].native(),
                                  bytes.size(),
                                  Utf16FromUtf8ForFileOpsSelfTest(Common::Crypto::EncodeHexDigest(originalDigest)),
                                  Utf16FromUtf8ForFileOpsSelfTest(Common::Crypto::EncodeHexDigest(currentDigest))));
        }

        NextStep(state, SelfTestState::Step::Phase9_PerItemConcurrency);
        return false;
    }

    return false;
}
case SelfTestState::Step::Phase9_PerItemConcurrency:
{
    const ULONGLONG nowTick = GetTickCount64();
    if (HasTimedOut(state, nowTick, 180'000ull))
    {
        Fail(L"Phase9_PerItemConcurrency timed out.");
        return true;
    }

    const std::filesystem::path srcDir = state.tempRoot / L"peritem-conc-src";
    const std::filesystem::path dstDir = state.tempRoot / L"peritem-conc-dst";

    constexpr size_t kFileBytes    = 2ull * 1024ull * 1024ull;
    constexpr uint64_t kSpeedLimit = 1ull * 1024ull * 1024ull;
    constexpr int kFileCount       = 4;

    if (state.stepState == 0)
    {
        static_cast<void>(SetPluginConfiguration(
            state.infoLocal.get(),
            R"json({"concurrencyMode":"manual","copyMoveMaxConcurrency":4,"deleteMaxConcurrency":8,"deleteRecycleBinMaxConcurrency":2,"enumerationSoftMaxBufferMiB":512,"enumerationHardMaxBufferMiB":2048})json"));

        if (! RecreateEmptyDirectory(srcDir) || ! RecreateEmptyDirectory(dstDir))
        {
            Fail(L"Failed to reset peritem-conc-src/peritem-conc-dst directories.");
            return true;
        }

        std::vector<std::filesystem::path> sources;
        sources.reserve(static_cast<size_t>(kFileCount));
        for (int i = 0; i < kFileCount; ++i)
        {
            const std::filesystem::path file = srcDir / std::format(L"c_{:02}.bin", i);
            if (! WriteTestFile(file, kFileBytes))
            {
                Fail(L"Failed to write per-item concurrency test file.");
                return true;
            }
            sources.push_back(file);
        }

        const FileSystemFlags flags = static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE);
        state.taskA                 = StartFileOperationAndGetId(state.fileOps,
                                                                 FILESYSTEM_COPY,
                                                                 FolderWindow::Pane::Left,
                                                                 FolderWindow::Pane::Right,
                                                                 state.fsLocal,
                                                                 std::move(sources),
                                                                 dstDir,
                                                                 flags,
                                                                 false,
                                                                 kSpeedLimit,
                                                                 FolderWindow::FileOperationState::ExecutionMode::PerItem);
        if (! state.taskA.has_value())
        {
            Fail(L"Failed to start per-item concurrency copy task.");
            return true;
        }

        state.stepState = 1;
        return false;
    }

    FolderWindow::FileOperationState::Task* task = state.taskA.has_value() ? state.fileOps->FindTask(state.taskA.value()) : nullptr;
    if (state.stepState == 1)
    {
        if (! task || ! task->HasStarted())
        {
            return false;
        }

        state.markerTick = nowTick;
        state.stepState  = 2;
        return false;
    }

    if (state.stepState == 2)
    {
        if (task)
        {
            unsigned int maxConc = 0;
            size_t inFlight      = 0;
            {
                std::scoped_lock lock(task->_progressMutex, task->_perItemInFlightCallsMutex);
                maxConc  = task->_perItemMaxConcurrency;
                inFlight = task->_perItemInFlightCallCount;
            }

            if (maxConc <= 1u)
            {
                Fail(L"Per-item concurrency expected >1, but task max concurrency is 1.");
                return true;
            }

            if (inFlight <= 1u)
            {
                if (state.markerTick != 0 && nowTick >= state.markerTick && (nowTick - state.markerTick) > 15'000ull)
                {
                    Fail(L"Expected >1 in-flight per-item calls but did not observe them.");
                    return true;
                }
                return false;
            }
        }

        state.stepState = 3;
        return false;
    }

    if (state.stepState == 3)
    {
        const auto it = state.taskA.has_value() ? state.completedTasks.find(state.taskA.value()) : state.completedTasks.end();
        if (it == state.completedTasks.end())
        {
            return false;
        }

        if (FAILED(it->second.hr))
        {
            Fail(std::format(L"Per-item concurrency copy task failed: 0x{:08X}.", static_cast<unsigned long>(it->second.hr)));
            return true;
        }

        const size_t dstCount = CountFiles(dstDir);
        if (dstCount != static_cast<size_t>(kFileCount))
        {
            Fail(std::format(L"Per-item concurrency output mismatch: expected {} files, got {}.", kFileCount, dstCount));
            return true;
        }

        std::error_code ec;
        for (int i = 0; i < kFileCount; ++i)
        {
            const auto file = dstDir / std::format(L"c_{:02}.bin", i);
            const auto size = std::filesystem::file_size(file, ec);
            if (ec || size != kFileBytes)
            {
                Fail(L"Per-item concurrency: destination file has incorrect size.");
                return true;
            }
            ec.clear();
        }

        NextStep(state, SelfTestState::Step::Phase10_PermanentDelete);
        return false;
    }

    return false;
}

#endif
