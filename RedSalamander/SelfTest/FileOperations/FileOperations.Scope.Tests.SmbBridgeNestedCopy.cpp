[[nodiscard]] bool RunFileOpsSmbBridgeNestedCopy(SelfTestState& state, std::wstring& unavailable) noexcept
{
    using State       = FolderWindow::FileOperationState;
    using Task        = State::Task;
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"SMB Bridge nested Copy: {}", reason));
        return false;
    };

    const auto registration = ResolveSmbSelfTestRootForSelfTest(unavailable);
    if (! registration)
        return true;
    const bool nativeComparison =
        EqualsIgnoreCase(state.runFilter, L"FileOps_SmbBridgeNestedCopy") && GetEnvVarTrimmed(L"REDSALAMANDER_FILEOPS_COMPARE_SMB_COLLECTION") == L"1";
    const std::wstring_view loopback = nativeComparison ? LR"(\\127.0.0.1\D$\)" : LR"(\\127.0.0.1\C$\)";
    if (! registration->starts_with(loopback))
    {
        unavailable = L"the witness requires a Windows loopback share with an independently readable NTFS backing directory";
        return true;
    }

    const std::filesystem::path relative(registration->substr(loopback.size()));
    const auto run     = relative.parent_path().parent_path();
    const auto backing = std::filesystem::path(nativeComparison ? L"D:\\" : L"C:\\") / relative;
    std::error_code error;
    if (relative.filename() != L"selftest" || relative.parent_path().filename() != L"scratch" || run.parent_path() != LR"(RedSalamander.Perf\runs)" ||
        ! RedSalamander::TestSupport::IsSafeTestRunId(run.filename().native()) || ! Common::Testing::IsAuthorizedTestSandboxPath(backing, {}, false, error))
        return reject(L"the share must expose the exact selftest directory of a marked disposable run");

    constexpr DWORD shareAll = FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE;
    const auto open          = [](const std::filesystem::path& path, DWORD access, DWORD share) noexcept
    {
        return wil::unique_hfile(CreateFileW(Common::Paths::ToExtendedWin32Path(path.native()).c_str(),
                                             access,
                                             share,
                                             nullptr,
                                             OPEN_EXISTING,
                                             FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT,
                                             nullptr));
    };
    const auto readId = [&](const std::filesystem::path& path, FILE_ID_INFO& identity) noexcept
    {
        const auto handle = open(path, FILE_READ_ATTRIBUTES, shareAll);
        return handle && GetFileInformationByHandleEx(handle.get(), FileIdInfo, &identity, sizeof(identity)) &&
               std::ranges::any_of(identity.FileId.Identifier, [](unsigned char digit) noexcept { return digit != 0u; });
    };
    const auto equalId = [](const FILE_ID_INFO& first, const FILE_ID_INFO& second) noexcept
    { return first.VolumeSerialNumber == second.VolumeSerialNumber && std::ranges::equal(first.FileId.Identifier, second.FileId.Identifier); };
    constexpr ULONG smbProtocol = 0x00020000u; // WNNC_NET_SMB.
    FILE_REMOTE_PROTOCOL_INFO protocol{};
    {
        const auto handle = open(*registration, FILE_READ_ATTRIBUTES, shareAll);
        if (! handle || ! GetFileInformationByHandleEx(handle.get(), FileRemoteProtocolInfo, &protocol, sizeof(protocol)) || protocol.Protocol != smbProtocol ||
            protocol.ProtocolMajorVersion < 2u || (protocol.Flags & REMOTE_PROTOCOL_INFO_FLAG_OFFLINE) != 0u)
            return reject(L"the registration did not open over online SMB 2 or later");
    }

    auto* const operations = state.fileOps;
    wil::com_ptr<IFileSystemIO> io;
    if (! operations || ! state.fsLocal || ! state.fsLocal.try_query_to(io.put()) || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"the idle Local provider is unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker activation;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! activation.Start())
        return reject(L"the no-activation guard is unavailable");
    RedSalamander::TestSupport::ScopedNonActivatingDesktopObserver desktop;
    if (! desktop.Start())
        return reject(L"the no-activation observer could not start");

    if (nativeComparison && ! RunLocalFolderCopyRouteComparison(*operations, state.fsLocal, backing, *registration))
        return reject(L"the paired Native SMB Copy benchmark failed");

    const auto suffix    = std::format(L"i69-bridge-copy-run-{}-{}", GetCurrentProcessId(), GetTickCount64());
    const auto localRoot = backing / suffix;
    const auto uncRoot   = std::filesystem::path(*registration) / suffix;
    if (! std::filesystem::create_directory(localRoot, error) || error)
        return reject(L"could not create the unique share fixture");
    bool passed              = false;
    const auto removeFixture = wil::scope_exit([&]() noexcept
    {
        if (passed)
            static_cast<void>(SelfTest::RemoveAll(localRoot));
    });
    ThroughputCaseScope scope(state, operations);
    EnsureFileOperationsSettingsForSelfTest().verifyAfterCopy = false;
    const auto holds                                          = [&](const std::filesystem::path& path, std::string_view expected) noexcept
    {
        std::string bytes;
        return ReadFileTextFsIo(io, path, bytes) && bytes == expected;
    };

    constexpr size_t clearCount          = 64u;
    const std::filesystem::path conflict = LR"(01-first\deep\00-occupied.bin)";
    const std::filesystem::path sibling  = LR"(02-other\deep)";
    const std::string incoming(64u, 'i');
    const std::string original(64u, 'o');
    const std::string substitute(64u, 'n');
    const auto copyPath = [&](size_t index) { return (index < clearCount / 2u ? conflict.parent_path() : sibling) / std::format(L"10-copy-{:03}.bin", index); };
    const auto copyBytes = [](size_t index) { return std::format("nested Bridge copy file {:03}", index); };
    enum class Answer
    {
        Replace,
        ReplacedOccupant,
        Cancel
    };
    enum class CopyRoute
    {
        Bridge,
        NativeCollected,
        NativeInline
    };
    const auto runSample = [&](Answer answer, CopyRoute route) noexcept
    {
        const bool replaceWhileWaiting = answer == Answer::ReplacedOccupant;
        const bool cancel              = answer == Answer::Cancel;
        const bool native              = route != CopyRoute::Bridge;
        const bool inlineConflict      = route == CopyRoute::NativeInline;
        const auto routeName           = inlineConflict ? L"Native nested inline" : native ? L"Native" : L"Bridge nested";
        const auto mode                = replaceWhileWaiting ? L"swapped" : cancel ? L"canceled" : L"unchanged";
        const auto routeFolder         = inlineConflict ? L"native-inline" : native ? L"native" : L"bridge";
        const auto local               = localRoot / routeFolder / mode;
        const auto unc                 = uncRoot / routeFolder / mode;
        const auto collision           = route == CopyRoute::NativeCollected ? std::filesystem::path(L"00-occupied.bin") : conflict;
        const auto source              = local / L"source" / L"tree";
        const auto destination         = local / L"destination" / L"tree";
        const auto current             = destination / collision;
        const auto former              = local / L"previous.bin";
        const auto next                = local / L"replacement.bin";
        const auto remoteFile          = unc / L"destination" / L"tree" / collision;
        if (! RecreateEmptyDirectory(source / conflict.parent_path()) || ! RecreateEmptyDirectory(source / sibling) ||
            ! RecreateEmptyDirectory(destination / conflict.parent_path()) || ! RecreateEmptyDirectory(destination / sibling) ||
            ! WriteFileTextFsIo(io, source / collision, incoming) || ! WriteFileTextFsIo(io, current, original) || ! WriteFileTextFsIo(io, next, substitute))
            return reject(L"the existing nested directory fixture could not be seeded");
        for (size_t index = 0u; index < clearCount; ++index)
        {
            if (! WriteFileTextFsIo(io, source / copyPath(index), copyBytes(index)))
                return reject(L"an independent file could not be seeded");
        }

        FILE_ID_INFO localId{}, remoteId{}, reopened{}, parent{}, remoteParent{}, nextId{};
        const auto listed = std::filesystem::last_write_time(current, error);
        if (error)
            return reject(L"could not read the initial occupant's timestamp");
        const auto incomingTime = listed - std::chrono::hours(24);
        std::filesystem::last_write_time(source / collision, incomingTime, error);
        if (error)
            return reject(L"could not seed a distinct incoming timestamp");
        std::filesystem::last_write_time(next, listed, error);
        if (error || ! readId(current, localId) || ! readId(remoteFile, remoteId) || ! readId(remoteFile, reopened) ||
            ! readId(current.parent_path(), parent) || ! readId(remoteFile.parent_path(), remoteParent) || ! readId(next, nextId) ||
            ! equalId(localId, remoteId) || ! equalId(remoteId, reopened) || ! equalId(parent, remoteParent) || equalId(localId, nextId) ||
            ! holds(remoteFile, original))
            return reject(L"SMB files or directories lacked repeatable IDs matching the NTFS backing");
        {
            const auto directory   = open(remoteFile.parent_path(), FILE_LIST_DIRECTORY | FILE_READ_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE);
            const auto conflicting = open(remoteFile.parent_path(), DELETE, shareAll);
            if (! directory || conflicting || GetLastError() != ERROR_SHARING_VIOLATION)
                return reject(L"the SMB parent did not enforce the directory pin");
        }
        if (! open(remoteFile.parent_path(), DELETE, shareAll))
            return reject(L"the parent did not regain delete access after the pin closed");

        const auto admitted = StartFileOperationAndGetId(operations,
                                                         FILESYSTEM_COPY,
                                                         FolderWindow::Pane::Left,
                                                         FolderWindow::Pane::Right,
                                                         state.fsLocal,
                                                         {unc / L"source" / L"tree"},
                                                         unc / L"destination",
                                                         FILESYSTEM_FLAG_RECURSIVE,
                                                         false,
                                                         0u,
                                                         State::ExecutionMode::PerItem,
                                                         false,
                                                         native ? wil::com_ptr<IFileSystem>{} : state.fsLocal);
        if (! admitted)
            return reject(L"the SMB folder merge was not admitted");
        const auto id = admitted.value();
        scope.tasks.push_back(id);
        uint64_t generation  = 0u;
        size_t questions     = 0u;
        size_t beforePrompt  = 0u;
        uint32_t collected   = 0u;
        uint64_t directories = 0u;
        uint64_t stages      = 0u;
        uint64_t nativeCount = 0u;
        bool submitted       = false;
        bool swapped         = false;
        const auto settled   = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* const task  = operations->FindTask(id);
            const auto prompt = TryGetConflictPromptCopy(task);
            if (task && prompt && prompt->buttonsPublishable && ! prompt->metadataLoading && prompt->generation != generation)
            {
                generation = prompt->generation;
                if (++questions == 1u)
                {
                    for (size_t index = 0u; index < clearCount; ++index)
                        if (holds(destination / copyPath(index), copyBytes(index)))
                            ++beforePrompt;
                    directories              = task->_bridgeSourceDirectoryEnumerationCount.load(std::memory_order_acquire);
                    stages                   = task->_perf.bridgeStageCreateCount.load(std::memory_order_acquire);
                    nativeCount              = task->_debugNativeDeferredCopyCount.load(std::memory_order_acquire);
                    collected                = prompt->remainingQuestions;
                    const bool exactQuestion = prompt->bucket == Task::ConflictBucket::RegularFileExists &&
                                               PromptHasAction(*prompt, Task::ConflictAction::Overwrite) && prompt->destinationPath == remoteFile.native() &&
                                               holds(current, original);
                    if (exactQuestion && replaceWhileWaiting)
                    {
                        FILE_ID_INFO replaced{};
                        std::error_code timestampError;
                        swapped = MoveFileW(current.c_str(), former.c_str()) && MoveFileW(next.c_str(), current.c_str()) &&
                                  std::filesystem::last_write_time(current, timestampError) == listed && ! timestampError && readId(remoteFile, replaced) &&
                                  equalId(replaced, nextId) && holds(current, substitute) && holds(former, original);
                    }
                    submitted = exactQuestion && (! replaceWhileWaiting || swapped) &&
                                task->SubmitConflictDecision(generation, cancel ? Task::ConflictAction::Cancel : Task::ConflictAction::Overwrite, false);
                    AppendLog(std::format(
                        L"SMB {} Copy {}: SMB {}.{}, before prompt={}/{}, enumerated={}, stages={}, collected={}, native deferred={}, swapped={}, accepted={}.",
                        routeName,
                        mode,
                        protocol.ProtocolMajorVersion,
                        protocol.ProtocolMinorVersion,
                        beforePrompt,
                        clearCount,
                        directories,
                        stages,
                        collected,
                        nativeCount,
                        swapped,
                        submitted));
                    if (submitted)
                        return false;
                }
                task->RequestCancel();
            }
            return state.completedTasks.contains(id) && operations->FindTask(id) == nullptr;
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(70)), .operationName = L"SMB folder Copy settles after its decision"});
        if (! settled.conditionMet)
            return reject(settled.timeoutDiagnostic);

        const auto& result = state.completedTasks.at(id);
        const auto summary = FindNotesCompletedSummary(operations, id);
        FileOperationsPopupInternal::TaskSnapshot card{};
        const bool hasCard     = TryGetPopupTaskSnapshot(operations, id, card);
        const bool replaced    = ! replaceWhileWaiting && ! cancel;
        const auto copiedCount = static_cast<unsigned long long>(clearCount + (replaced ? 1u : 0u));
        const auto copiedText  = FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_COPIED, copiedCount);
        auto expected          = copiedText;
        if (replaceWhileWaiting)
        {
            const auto failedText = FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_FAILED, 1ull);
            expected              = FormatEmbeddedStringResource(nullptr, IDS_FMT_FILEOPS_TERMINAL_FACT_JOIN, copiedText, failedText);
        }
        const auto storedTime = std::filesystem::last_write_time(current, error);
        bool exactDisk        = ! error && storedTime == (replaced ? incomingTime : listed) && holds(source / collision, incoming) &&
                                holds(current,
                                      replaced              ? incoming
                                      : replaceWhileWaiting ? substitute
                                                            : original) &&
                                std::filesystem::last_write_time(source / collision, error) == incomingTime && ! error;
        FILE_ID_INFO finalId{};
        if (replaceWhileWaiting)
            exactDisk = exactDisk && holds(former, original) && readId(remoteFile, finalId) && equalId(finalId, nextId);
        for (size_t index = 0u; index < clearCount; ++index)
            exactDisk = holds(source / copyPath(index), copyBytes(index)) && holds(destination / copyPath(index), copyBytes(index)) && exactDisk;
        size_t files     = 0u;
        size_t artifacts = 0u;
        std::error_code walkError;
        for (std::filesystem::recursive_directory_iterator entry(local, walkError), end; ! walkError && entry != end; entry.increment(walkError))
        {
            if (! entry->is_directory(walkError))
                ++files;
            if (FileOperationArtifacts::HasPossibleArtifactName(entry->path().filename().native()))
                ++artifacts;
        }
        exactDisk                   = exactDisk && ! walkError && files == 2u * (clearCount + 1u) + 1u;
        const size_t failedCount    = replaceWhileWaiting ? 1u : 0u;
        const bool exactCard        = summary && hasCard && card.finished && card.completedSummaryProjected &&
                                      (cancel || (summary->resultSummary == expected && card.resultSummary == expected)) &&
                                      summary->completedWorkItemCount == copiedCount && summary->failedWorkItemCount == failedCount &&
                                      summary->skippedWorkItemCount == 0u && summary->indeterminateWorkItemCount == 0u && ! card.hasIndeterminateResult;
        const size_t expectedStages = native ? (route == CopyRoute::NativeCollected && replaced ? 1u : 0u) : copiedCount;
        const HRESULT expectedHr    = cancel ? HRESULT_FROM_WIN32(ERROR_CANCELLED) : replaceWhileWaiting ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : S_OK;
        const bool exactResult      = result.hr == expectedHr && result.conflictPromptCount == 1u && result.bridgeStageCreateCount == expectedStages;
        std::vector<State::TaskDiagnosticEntry> diagnostics;
        operations->CollectDiagnostics(diagnostics);
        const bool changed = std::ranges::any_of(diagnostics,
                                                 [&](const auto& entry) noexcept
        {
            return entry.taskId == id && entry.category == L"bridge.conflict.collectedItemChanged" &&
                   entry.status == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) && entry.destinationPath == remoteFile.native();
        });
        AppendLog(std::format(L"SMB {} Copy {} result: status=0x{:08X}, questions={}, stages={}, files={}, private artifacts={}, changed={}, "
                              L"disk={}, card='{}', exact card={}.",
                              routeName,
                              mode,
                              static_cast<unsigned long>(result.hr),
                              questions,
                              result.bridgeStageCreateCount,
                              files,
                              artifacts,
                              changed,
                              exactDisk,
                              card.resultSummary,
                              exactCard));
        const bool expectedRoute    = native ? directories == 0u && stages == 0u && nativeCount == (inlineConflict ? 0u : 1u)
                                             : directories != 0u && stages == clearCount && nativeCount == 0u;
        const bool expectedQuestion = inlineConflict ? collected == 0u : collected == 1u && beforePrompt == clearCount;
        return submitted && questions == 1u && expectedQuestion && expectedRoute && exactResult && exactDisk && artifacts == 0u && exactCard &&
               changed == replaceWhileWaiting && desktop.Sample();
    };

    const bool swapped = runSample(Answer::ReplacedOccupant, CopyRoute::Bridge);
    passed             = ! operations->HasActiveOperations() && runSample(Answer::Replace, CopyRoute::Bridge) && swapped;
    if (nativeComparison && ! operations->HasActiveOperations())
    {
        const bool nativeSwapped = runSample(Answer::ReplacedOccupant, CopyRoute::NativeCollected);
        const bool nativeReplace = ! operations->HasActiveOperations() && runSample(Answer::Replace, CopyRoute::NativeCollected);
        const bool nativeCancel  = ! operations->HasActiveOperations() && runSample(Answer::Cancel, CopyRoute::NativeCollected);
        const bool nativeInline  = ! operations->HasActiveOperations() && runSample(Answer::Replace, CopyRoute::NativeInline);
        passed                   = nativeInline && nativeCancel && nativeReplace && nativeSwapped && passed;
    }
    if (! desktop.Finish())
        return reject(std::format(L"desktop observation failed (reason={}, owned foreground transitions={})",
                                  static_cast<int>(desktop.Failure()),
                                  desktop.OwnedForegroundTransitions()));
    return passed;
}
