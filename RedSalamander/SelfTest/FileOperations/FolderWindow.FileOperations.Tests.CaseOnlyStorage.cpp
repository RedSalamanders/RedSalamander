// Exercise the real Local pathname provider. Drop the reply only after Windows has
// actually moved the bytes. The share fixture uses exactly the same assertions.
[[nodiscard]] bool RunLostNativeRenameReplyChecks(IFileSystem& provider, const wil::com_ptr<IFileSystemIO>& io, const std::filesystem::path& root) noexcept
{
    constexpr std::wstring_view sourceVariable = L"REDSALAMANDER_FILEOPS_LOSE_RENAME_REPLY_SOURCE";
    constexpr std::wstring_view stepVariable   = L"REDSALAMANDER_FILEOPS_LOSE_RENAME_REPLY_STEP";
    constexpr std::wstring_view landedVariable = L"REDSALAMANDER_FILEOPS_LOST_RENAME_REPLY_PATH";
    if (! GetEnvVarTrimmed(sourceVariable).empty() || ! GetEnvVarTrimmed(stepVariable).empty() || ! GetEnvVarTrimmed(landedVariable).empty())
        return false;

    try
    {
        for (const std::wstring_view step : {L"direct", L"first", L"second"})
        {
            const auto directory               = root / std::format(L"lost-reply-{}", step);
            const auto source                  = directory / L"Original.bin";
            const auto destination             = directory / (step == L"direct" ? L"Delivered.bin" : L"original.bin");
            constexpr std::string_view payload = "Native rename committed before the response was lost.";
            if (! CreateDirectoryW(directory.c_str(), nullptr) || ! SelfTest::WriteTextFile(source, payload))
                return false;

            const auto extendedSource = MakeExtendedPathForSelfTest(source);
            RedSalamander::TestSupport::ScopedEnvironmentVariable watch(sourceVariable, extendedSource);
            RedSalamander::TestSupport::ScopedEnvironmentVariable point(stepVariable, step);
            RedSalamander::TestSupport::ScopedEnvironmentVariable observed(landedVariable, std::nullopt);
            FileOpsRecursiveProgressRecorder recorder;
            const HRESULT result = provider.MoveItem(source.c_str(), destination.c_str(), FILESYSTEM_FLAG_NONE, nullptr, &recorder, nullptr);
            const auto& receipt  = recorder.lastMutationResult;
            const std::filesystem::path landed(GetEnvVarTrimmed(landedVariable));
            if (result != HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE) || recorder.completedCount != 1u || recorder.lastCompletedStatus != result ||
                recorder.issueCount != 0u || ! receipt || receipt->outcomeKnown || receipt->mutationCommitted || receipt->originalStillPresent ||
                ! GetEnvVarTrimmed(stepVariable).empty() || landed.parent_path().native() != MakeExtendedPathForSelfTest(directory))
            {
                AppendLog(std::format(L"Lost native rename reply at {}: hr=0x{:08X}, completions={}, questions={}, receipt={}, landed={}",
                                      step,
                                      static_cast<uint32_t>(result),
                                      recorder.completedCount,
                                      recorder.issueCount,
                                      receipt.has_value(),
                                      landed.filename().native()));
                return false;
            }
            if (step == L"first")
            {
                if (! landed.filename().native().starts_with(source.filename().native() + L".") ||
                    ! FileOperationArtifacts::HasPossibleOriginalArtifactName(landed.filename().native()))
                    return false;
            }
            else if (landed.filename().native() != destination.filename().native())
                return false;

            // Check the actual enumerated spelling and exact inventory. The old name can
            // still open the new file when only the case changed.
            std::error_code ec;
            std::filesystem::directory_iterator entry(directory, ec);
            if (ec || entry == std::filesystem::directory_iterator{} || entry->path().filename().native() != landed.filename().native())
                return false;
            const auto survivor = entry->path();
            entry.increment(ec);
            if (ec || entry != std::filesystem::directory_iterator{})
                return false;
            const DWORD attributes = GetFileAttributesW(survivor.c_str());
            std::string bytes;
            if (attributes == INVALID_FILE_ATTRIBUTES || (attributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0u ||
                ! ReadFileTextFsIo(io, survivor, bytes) || bytes != payload || ! DeleteFileW(survivor.c_str()) || ! RemoveDirectoryW(directory.c_str()))
                return false;
            AppendLog(std::format(L"Lost native rename reply at {}: one unknown receipt, no retry or rollback, one exact surviving payload.", step));
        }
    }
    catch (const std::system_error& error)
    {
        AppendLog(std::format(L"Lost rename reply fixture setup error {}", error.code().value()));
        return false;
    }
    return true;
}

[[nodiscard]] bool RunFileOpsCaseOnlyFileRenameStorageChecks(SelfTestState& state) noexcept
{
    const auto reject = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"Case-only file rename storage: {}", reason));
        return false;
    };
    auto* folder     = TryGetFolderWindow(state.mainWindow);
    auto* operations = TryGetFileOps(folder);
    if (! folder || ! operations || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"owner or initial worker quiet point unavailable");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker blocker;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! blocker.Start())
        return reject(L"no-activation guard unavailable");
    const HWND foreground    = GetForegroundWindow();
    const HWND originalPopup = operations->GetPopupHwndForSelfTest();
    const auto fileSystem    = folder->GetFileSystem(FolderWindow::Pane::Left);
    wil::com_ptr<IFileSystemIO> io;
    if (! fileSystem || folder->GetFileSystemPluginId(FolderWindow::Pane::Left) != kPluginIdLocal || ! fileSystem.try_query_to(io.put()))
        return reject(L"actual Local pane provider unavailable");

    const auto root                = state.tempRoot / L"case-only-file-rename-storage";
    const auto hostSource          = root / L"host" / L"MixedCase_r\u00E9vision_\u6771\u4EAC.BIN";
    const auto hostDestination     = hostSource.parent_path() / L"mixedcase_r\u00E9vision_\u6771\u4EAC.bin";
    const auto providerSource      = root / L"provider" / L"Rollback_r\u00E9vision_\u6771\u4EAC.BIN";
    const auto providerDestination = providerSource.parent_path() / L"rollback_r\u00E9vision_\u6771\u4EAC.bin";
    const auto hostReference       = root / L"references" / L"host.bin";
    const auto providerReference   = root / L"references" / L"provider.bin";
    if (! RecreateEmptyDirectory(root))
        return reject(L"case-owned fixture root unavailable");
    uint64_t taskId       = 0u;
    bool cleanupQuiet     = true;
    const auto removeRoot = wil::scope_exit([&]() noexcept
    {
        if (cleanupQuiet)
            static_cast<void>(SelfTest::RemoveAll(root));
        else
            AppendLog(L"Case-only rename cleanup: worker retirement failed; owned fixture retained.");
    });
    if (! WriteFilledTestFile(hostSource, 4099u, 0xA7u) || ! WriteFilledTestFile(hostReference, 4099u, 0xA7u) ||
        ! WriteFilledTestFile(providerSource, 2053u, 0x3Cu) || ! WriteFilledTestFile(providerReference, 2053u, 0x3Cu))
        return reject(L"case-owned distinct payloads/references unavailable");
    // This fixed local fixture needs the native FILE_ID_INFO as independent storage
    // evidence, not a general cross-provider identity utility. Open the exact entry
    // no-follow and reject links/directories before querying its file ID.
    const auto readId = [](const std::filesystem::path& path, FILE_ID_INFO& id) noexcept
    {
        const auto extended = MakeExtendedPathForSelfTest(path);
        wil::unique_hfile file(CreateFileW(extended.c_str(),
                                           FILE_READ_ATTRIBUTES,
                                           FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                           nullptr,
                                           OPEN_EXISTING,
                                           FILE_FLAG_OPEN_REPARSE_POINT,
                                           nullptr));
        FILE_ATTRIBUTE_TAG_INFO attributes{};
        return file && GetFileInformationByHandleEx(file.get(), FileAttributeTagInfo, &attributes, sizeof(attributes)) &&
               (attributes.FileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) == 0u &&
               GetFileInformationByHandleEx(file.get(), FileIdInfo, &id, sizeof(id));
    };
    const auto sameId = [](const FILE_ID_INFO& left, const FILE_ID_INFO& right) noexcept
    {
        return left.VolumeSerialNumber == right.VolumeSerialNumber &&
               std::memcmp(left.FileId.Identifier, right.FileId.Identifier, sizeof(left.FileId.Identifier)) == 0;
    };
    const auto oneExactLeaf = [](const std::filesystem::path& parent, std::wstring_view expected) noexcept
    {
        const DWORD attributes = GetFileAttributesW(MakeExtendedPathForSelfTest(parent).c_str());
        if (attributes == INVALID_FILE_ATTRIBUTES || (attributes & FILE_ATTRIBUTE_DIRECTORY) == 0u || (attributes & FILE_ATTRIBUTE_REPARSE_POINT) != 0u)
            return false;
        std::error_code ec;
        std::filesystem::directory_iterator entry(parent, std::filesystem::directory_options::none, ec);
        size_t count = 0u;
        for (; ! ec && entry != std::filesystem::directory_iterator{}; entry.increment(ec))
        {
            const auto path             = entry->path();
            const DWORD childAttributes = GetFileAttributesW(MakeExtendedPathForSelfTest(path).c_str());
            if (++count > 1u || path.filename().native() != expected || childAttributes == INVALID_FILE_ATTRIBUTES ||
                (childAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0u)
                return false;
        }
        // Enumerated exact casing is authoritative: exists(old spelling) also succeeds
        // after case-only rename on a case-insensitive volume and proves no name change.
        return ! ec && count == 1u;
    };
    const auto digest = [](const std::string& bytes) noexcept
    {
        Common::Crypto::Blake3Hasher hasher;
        hasher.Update(std::as_bytes(std::span<const char>(bytes.data(), bytes.size())));
        return hasher.Finalize();
    };
    FILE_ID_INFO hostId{};
    FILE_ID_INFO providerId{};
    std::string hostBytes;
    std::string providerBytes;
    if (! readId(hostSource, hostId) || ! readId(providerSource, providerId) || ! ReadFileTextFsIo(io, hostSource, hostBytes) ||
        ! ReadFileTextFsIo(io, providerSource, providerBytes) || hostBytes.size() != 4099u || providerBytes.size() != 2053u ||
        ! FilesEqualBytes(hostSource, hostReference) || ! FilesEqualBytes(providerSource, providerReference) ||
        ! oneExactLeaf(hostSource.parent_path(), hostSource.filename().native()) ||
        ! oneExactLeaf(providerSource.parent_path(), providerSource.filename().native()))
        return reject(L"original file IDs, exact names or byte references unavailable");
    const auto hostDigest          = digest(hostBytes);
    const auto providerDigest      = digest(providerBytes);
    const bool autoDismiss         = operations->GetAutoDismissSuccess();
    const bool autoAccept          = HostGetAutoAcceptPrompts();
    const auto promptOverride      = HostGetTestPromptResultOverride();
    const auto restorePresentation = [&]() noexcept
    {
        HostSetAutoAcceptPrompts(autoAccept);
        if (promptOverride == HOST_PROMPT_RESULT_NONE)
            HostClearTestPromptResultOverride();
        else
            HostSetTestPromptResultOverride(promptOverride);
        operations->SetAutoDismissSuccess(autoDismiss);
        return operations->DebugFlushPendingSettingsSaveForSelfTest(5'000u);
    };
    auto restorePresentationGuard = wil::scope_exit([&]() noexcept { static_cast<void>(restorePresentation()); });
    operations->SetAutoDismissSuccess(false);
    HostSetAutoAcceptPrompts(false);
    HostClearTestPromptResultOverride();
    struct Observation final
    {
        uint64_t taskId    = 0u;
        unsigned int count = 0u;
        HRESULT result     = E_PENDING;
    };
    auto observation            = std::make_shared<Observation>();
    const uint64_t subscription = folder->AddFileOperationCompletedCallback([observation](const FolderWindow::FileOperationCompletedEvent& event) noexcept
    {
        if (event.taskId == observation->taskId)
        {
            observation->result = event.hr;
            ++observation->count;
        }
    });
    const auto drain            = wil::scope_exit([&]() noexcept
    {
        cleanupQuiet = CancelOutstandingSelfTestOperations(operations);
        if (cleanupQuiet && taskId != 0u)
        {
            const auto retired = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
                return ! operations->FindTask(taskId);
            }, {.timeout = SelfTest::Scale(std::chrono::seconds(30)), .operationName = L"D8 failure cleanup worker retirement"});
            cleanupQuiet       = retired.conditionMet;
        }
        folder->RemoveFileOperationCompletedCallback(subscription);
        if (cleanupQuiet && taskId != 0u)
        {
            operations->DismissCompletedTask(taskId);
            operations->DebugRemoveDiagnosticsForTask(taskId);
            state.completedTasks.erase(taskId);
        }
        if (cleanupQuiet && ! originalPopup && operations->GetPopupHwndForSelfTest())
            operations->DebugResetPopupForSelfTest();
    });
    const auto promptsBefore    = HostGetTestPromptRequestCount();
    std::filesystem::path admittedParent;
    const HRESULT admitted =
        operations->AdmitInlineRename(FolderWindow::Pane::Left, fileSystem, hostSource, hostDestination.filename().native(), &taskId, &admittedParent);
    if (FAILED(admitted) || taskId == 0u || admittedParent != hostSource.parent_path())
        return reject(L"actual pane-bound InlineRename admission failed");
    observation->taskId = taskId;
    cleanupQuiet        = false;
    const auto quiet    = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
        return observation->count == 1u && ! operations->FindTask(taskId) && ! operations->HasActiveOperations();
    }, {.timeout = SelfTest::Scale(std::chrono::seconds(8)), .operationName = L"D8 real host case-only rename post-join quiet point"});
    if (! quiet.conditionMet || observation->result != S_OK || GetForegroundWindow() != foreground || HostGetTestPromptRequestCount() != promptsBefore)
        return reject(L"real host case-only rename failed, duplicated completion, prompted or activated");
    cleanupQuiet = true;
    FILE_ID_INFO hostAfterId{};
    std::string hostAfterBytes;
    const auto completion = state.completedTasks.find(taskId);
    if (! oneExactLeaf(hostSource.parent_path(), hostDestination.filename().native()) || ! readId(hostDestination, hostAfterId) ||
        ! sameId(hostId, hostAfterId) || ! ReadFileTextFsIo(io, hostDestination, hostAfterBytes) || hostAfterBytes != hostBytes ||
        digest(hostAfterBytes) != hostDigest || ! FilesEqualBytes(hostDestination, hostReference) || completion == state.completedTasks.end() ||
        completion->second.hr != S_OK || completion->second.sourceItemResults.size() != 1u || ! completion->second.sourceItemResults.front().has_value())
        return reject(L"host final exact casing, file ID, bytes/BLAKE3, no-temp inventory or dense result failed");
    const auto& result = completion->second.sourceItemResults.front().value();
    if (result.strategy != FileOperations::OperationStrategy::Native || result.completion != FileOperations::ItemCompletion::Completed ||
        result.status != S_OK || result.publication != FileOperations::PublicationState::Published ||
        result.sourceDisposition != FileOperations::SourceDisposition::Removed || result.finalSourcePath != hostSource.native() ||
        result.finalDestinationPath != hostDestination.native())
        return reject(L"actual host typed result did not retain Completed/Published/Removed rename truth");
    AppendLog(std::format(L"D8 host task={} AdmitInlineRename/RenameIfUnchanged: exact leaf='{}', volume={:016X}, fileId={}, bytes={}, BLAKE3={}; "
                          L"identity/exact bytes retained, no case-only hop (.rs-bak) siblings, one S_OK callback after retirement, foreground preserved",
                          taskId,
                          hostDestination.filename().native(),
                          hostAfterId.VolumeSerialNumber,
                          Utf16FromUtf8ForFileOpsSelfTest(Common::Crypto::EncodeHexDigest(std::as_bytes(std::span{hostAfterId.FileId.Identifier}))),
                          hostAfterBytes.size(),
                          Utf16FromUtf8ForFileOpsSelfTest(Common::Crypto::EncodeHexDigest(hostDigest))));

    try
    {
        constexpr std::wstring_view failVariable     = L"REDSALAMANDER_FILEOPS_CASE_RENAME_SECOND_LEG_FAIL_PATH";
        constexpr std::wstring_view firstLegVariable = L"REDSALAMANDER_FILEOPS_CASE_RENAME_FIRST_LEG_PATH";
        constexpr std::wstring_view revertedVariable = L"REDSALAMANDER_FILEOPS_CASE_RENAME_REVERTED";
        if (! GetEnvVarTrimmed(failVariable).empty() || ! GetEnvVarTrimmed(firstLegVariable).empty() || ! GetEnvVarTrimmed(revertedVariable).empty())
            return reject(L"another provider second-leg fixture is configured");
        const auto extendedSource = MakeExtendedPathForSelfTest(providerSource);
        RedSalamander::TestSupport::ScopedEnvironmentVariable failScope(failVariable, extendedSource);
        RedSalamander::TestSupport::ScopedEnvironmentVariable firstLegScope(firstLegVariable, std::nullopt);
        RedSalamander::TestSupport::ScopedEnvironmentVariable revertedScope(revertedVariable, std::nullopt);
        // This distinct synchronous public-provider route retains the existing temp
        // fallback and ordinary revert. It is explicitly not a host InlineRename task.
        const HRESULT providerResult =
            fileSystem->RenameItem(providerSource.c_str(), providerDestination.c_str(), FILESYSTEM_FLAG_NONE, nullptr, nullptr, nullptr);
        const auto temporaryName = GetEnvVarTrimmed(firstLegVariable);
        const std::filesystem::path temporaryPath(temporaryName);
        FILE_ID_INFO providerAfterId{};
        std::string providerAfterBytes;
        if (providerResult != HRESULT_FROM_WIN32(ERROR_WRITE_FAULT) || ! GetEnvVarTrimmed(failVariable).empty() || temporaryName.empty() ||
            temporaryPath.parent_path().native() != MakeExtendedPathForSelfTest(providerSource.parent_path()) ||
            ! temporaryPath.filename().native().starts_with(providerSource.filename().native() + L".") ||
            ! FileOperationArtifacts::HasPossibleOriginalArtifactName(temporaryPath.filename().native()) || GetEnvVarTrimmed(revertedVariable) != L"1" ||
            ! oneExactLeaf(providerSource.parent_path(), providerSource.filename().native()) || ! readId(providerSource, providerAfterId) ||
            ! sameId(providerId, providerAfterId) || ! ReadFileTextFsIo(io, providerSource, providerAfterBytes) || providerAfterBytes != providerBytes ||
            digest(providerAfterBytes) != providerDigest || ! FilesEqualBytes(providerSource, providerReference) || GetForegroundWindow() != foreground ||
            operations->HasActiveOperations())
            return reject(L"provider real-first-hop/controlled-second-leg/ordinary-rollback exact name/ID/bytes/no-temp proof failed");
        AppendLog(
            std::format(L"D8 provider RenameItem/RenameCaseOnlyWithTemp: actual first-hop temporary='{}'; leg-two injected ERROR_WRITE_FAULT; "
                        L"ordinary MoveFileExW rollback succeeded, exact restored leaf='{}', volume={:016X}, fileId={}, bytes={}, BLAKE3={}; no temp siblings",
                        temporaryName,
                        providerSource.filename().native(),
                        providerAfterId.VolumeSerialNumber,
                        Utf16FromUtf8ForFileOpsSelfTest(Common::Crypto::EncodeHexDigest(std::as_bytes(std::span{providerAfterId.FileId.Identifier}))),
                        providerAfterBytes.size(),
                        Utf16FromUtf8ForFileOpsSelfTest(Common::Crypto::EncodeHexDigest(providerDigest))));
    }
    catch (const std::system_error& error)
    {
        // Canonical environment scopes throw on Win32 setup failure; restore them
        // before reporting failure at this noexcept selftest boundary.
        Debug::Error(L"D8 environment setup failed (error={}).", error.code().value());
        return reject(L"canonical environment scope setup failed");
    }
    if (! RunLostNativeRenameReplyChecks(*fileSystem.get(), io, root))
        return reject(L"lost native rename response did not preserve the exact landing name, bytes and uncertain result");
    enum class BoundRenameReply
    {
        HardLinkCollision,
        HardLinkReplyLost,
        CommittedReplyLost,
        CaseOnlyCommittedReplyLost,
    };
    try
    {
        wil::com_ptr<IFileSystemObjectBinding> binding;
        if (! fileSystem.try_query_to(binding.put()))
            return reject(L"exact-handle rename provider unavailable");
        using Env = RedSalamander::TestSupport::ScopedEnvironmentVariable;
        for (const auto scenario : {BoundRenameReply::HardLinkCollision,
                                    BoundRenameReply::HardLinkReplyLost,
                                    BoundRenameReply::CommittedReplyLost,
                                    BoundRenameReply::CaseOnlyCommittedReplyLost})
        {
            const auto directory                = root / std::format(L"bound-rename-reply-{}", static_cast<unsigned>(scenario));
            const auto source                   = directory / L"Original.bin";
            const bool caseOnly                 = scenario == BoundRenameReply::CaseOnlyCommittedReplyLost;
            const auto destination              = directory / (caseOnly ? L"original.bin" : L"Delivered.bin");
            const bool collision                = scenario == BoundRenameReply::HardLinkCollision;
            const bool sameObjectAtBothNames    = collision || scenario == BoundRenameReply::HardLinkReplyLost;
            const bool expectCommitted          = ! sameObjectAtBothNames;
            const bool expectKnown              = collision || expectCommitted;
            constexpr std::string_view contents = "Exact bytes of the handle-bound rename source";
            std::error_code linkError;
            if (! CreateDirectoryW(directory.c_str(), nullptr) || ! SelfTest::WriteTextFile(source, contents) ||
                (sameObjectAtBothNames && ! Common::Testing::CreateSandboxedHardLink(destination, source, linkError)))
                return reject(L"exact-handle rename reply fixture could not create the required payload and names");
            FILE_ID_INFO originalId{};
            if (! readId(source, originalId))
                return reject(L"exact-handle rename reply fixture could not read the initial file ID");

            const auto destinationText = MakeExtendedPathForSelfTest(destination);
            const Env failurePath(L"REDSALAMANDER_FILEOPS_RENAME_EX_FAILURE_PATH",
                                  sameObjectAtBothNames ? std::optional<std::wstring_view>(destinationText) : std::nullopt);
            const Env failureCode(L"REDSALAMANDER_FILEOPS_RENAME_EX_FAILURE_ERROR", std::to_wstring(collision ? ERROR_ALREADY_EXISTS : ERROR_IO_INCOMPLETE));
            const Env failureFired(L"REDSALAMANDER_FILEOPS_RENAME_EX_FAILURE_FIRED", std::nullopt);
            const Env committedPath(L"REDSALAMANDER_FILEOPS_RENAME_COMMITTED_FAILURE_PATH",
                                    sameObjectAtBothNames ? std::nullopt : std::optional<std::wstring_view>(destinationText));
            const Env committedFired(L"REDSALAMANDER_FILEOPS_RENAME_COMMITTED_FAILURE_FIRED", std::nullopt);

            constexpr auto flags = static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_METADATA | FILESYSTEM_BIND_RENAME);
            wil::com_ptr<IFileSystemBoundObject> selected;
            if (binding->BindObject(source.c_str(), flags, selected.put()) != S_OK || ! selected)
                return reject(L"exact-handle rename reply fixture could not bind the selected file");
            FileSystemConditionalMutationResult receipt{.sizeBytes = sizeof(FileSystemConditionalMutationResult)};
            wil::com_ptr<IFileSystemBoundObject> renamed;
            const HRESULT renameStatus = selected->RenameIfUnchanged(destination.c_str(), nullptr, FILESYSTEM_FLAG_NONE, nullptr, &receipt, renamed.put());
            const HRESULT expected     = collision               ? HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS)
                                         : sameObjectAtBothNames ? HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE)
                                                                 : S_OK;
            const auto firedVar =
                sameObjectAtBothNames ? L"REDSALAMANDER_FILEOPS_RENAME_EX_FAILURE_FIRED" : L"REDSALAMANDER_FILEOPS_RENAME_COMMITTED_FAILURE_FIRED";
            if (renameStatus != expected || GetEnvVarTrimmed(firedVar).empty() || (receipt.outcomeKnown != FALSE) != expectKnown ||
                (receipt.mutationCommitted != FALSE) != expectCommitted || static_cast<bool>(renamed) != expectCommitted ||
                (expectKnown && (receipt.originalStillPresent != FALSE) != collision))
            {
                AppendLog(std::format(L"Bound rename scenario {}: actual HR=0x{:08X}, expected=0x{:08X}, known={}, committed={}, original={}",
                                      static_cast<unsigned>(scenario),
                                      static_cast<uint32_t>(renameStatus),
                                      static_cast<uint32_t>(expected),
                                      receipt.outcomeKnown,
                                      receipt.mutationCommitted,
                                      receipt.originalStillPresent));
                return reject(L"exact-handle rename misreported a hard link, refusal or lost acknowledgment");
            }
            selected.reset();
            renamed.reset();

            FILE_ID_INFO destinationId{};
            std::string bytes;
            if (! readId(destination, destinationId) || ! sameId(originalId, destinationId) || ! ReadFileTextFsIo(io, destination, bytes) || bytes != contents)
                return reject(L"exact-handle rename reply changed the destination ID or bytes");
            if (sameObjectAtBothNames)
            {
                FILE_ID_INFO sourceId{};
                std::error_code ec;
                size_t names              = 0u;
                bool exactSourceName      = false;
                bool exactDestinationName = false;
                for (std::filesystem::directory_iterator entry(directory, ec); ! ec && entry != std::filesystem::directory_iterator{}; entry.increment(ec))
                {
                    ++names;
                    exactSourceName |= entry->path().filename() == source.filename();
                    exactDestinationName |= entry->path().filename() == destination.filename();
                }
                if (ec || names != 2u || ! exactSourceName || ! exactDestinationName || ! readId(source, sourceId) || ! sameId(originalId, sourceId) ||
                    ! ReadFileTextFsIo(io, source, bytes) || bytes != contents)
                    return reject(L"a refused or unconfirmed hard-link rename did not retain both exact entries");
            }
            else if (! oneExactLeaf(directory, destination.filename().native()))
                return reject(L"a committed exact-handle rename did not leave the single expected spelling");
        }
    }
    catch (const std::system_error& error)
    {
        AppendLog(std::format(L"Exact-handle rename reply fixture setup error {}", error.code().value()));
        return false;
    }
    AppendLog(
        L"Exact-handle rename replies: two surviving hard links do not prove a rename; both real committed controls retain one exact name, ID and payload.");
    enum class CollisionCase
    {
        SharedOpen,
        ReadOnlyAttributeDenied,
        SwappedBeforeReplace,
    };
    for (const auto scenario : {CollisionCase::SharedOpen, CollisionCase::ReadOnlyAttributeDenied, CollisionCase::SwappedBeforeReplace})
    {
        operations->DismissCompletedTask(taskId);
        operations->DebugRemoveDiagnosticsForTask(taskId);
        state.completedTasks.erase(taskId);
        taskId       = 0u;
        *observation = {};

        constexpr std::string_view kIncoming   = "the inline rename source payload";
        constexpr std::string_view kOccupant   = "the original destination payload";
        constexpr std::string_view kSubstitute = "a different item added after the question";
        const auto caseRoot                    = root / std::format(L"inline-collision-{}", static_cast<unsigned int>(scenario));
        const auto source                      = caseRoot / L"source.bin";
        const auto destination                 = caseRoot / L"occupied.bin";
        const auto sibling                     = caseRoot / L"occupied (2).bin";
        const auto displaced                   = caseRoot / L"previous-occupant.bin";
        FILE_ID_INFO sourceId{};
        FILE_ID_INFO occupantId{};
        if (! RecreateEmptyDirectory(caseRoot) || ! WriteFileTextFsIo(io, source, kIncoming) || ! WriteFileTextFsIo(io, destination, kOccupant) ||
            ! readId(source, sourceId) || ! readId(destination, occupantId) || sameId(sourceId, occupantId))
            return reject(L"Inline Rename collision requires distinct, independently identified payloads");

        wil::unique_hfile held;
        wil::unique_hfile daclHandle;
        wil::unique_hlocal_ptr<void> originalDescriptor;
        PACL originalDacl     = nullptr;
        bool daclChanged      = false;
        const auto restoreAcl = [&]() noexcept
        {
            if (! daclChanged)
                return true;
            if (SetSecurityInfo(daclHandle.get(), SE_FILE_OBJECT, DACL_SECURITY_INFORMATION, nullptr, nullptr, originalDacl, nullptr) != ERROR_SUCCESS)
                return false;
            daclChanged = false;
            return SetFileAttributesW(destination.c_str(), FILE_ATTRIBUTE_NORMAL) != FALSE;
        };
        const auto resetAcl = wil::scope_exit([&]() noexcept { static_cast<void>(restoreAcl()); });
        if (scenario == CollisionCase::SharedOpen)
        {
            held.reset(CreateFileW(destination.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr, OPEN_EXISTING, 0u, nullptr));
            if (! held)
                return reject(L"could not hold the destination without delete sharing");
        }
        if (scenario == CollisionCase::ReadOnlyAttributeDenied)
        {
            if (! SetFileAttributesW(destination.c_str(), FILE_ATTRIBUTE_READONLY))
                return reject(L"could not mark the destination read-only");
            daclHandle.reset(CreateFileW(destination.c_str(),
                                         READ_CONTROL | WRITE_DAC,
                                         FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                         nullptr,
                                         OPEN_EXISTING,
                                         FILE_FLAG_OPEN_REPARSE_POINT,
                                         nullptr));
            if (! daclHandle)
                return reject(L"could not hold the exact destination to restore its DACL");
            PSECURITY_DESCRIPTOR descriptor = nullptr;
            const DWORD securityStatus =
                GetSecurityInfo(daclHandle.get(), SE_FILE_OBJECT, DACL_SECURITY_INFORMATION, nullptr, nullptr, &originalDacl, nullptr, &descriptor);
            originalDescriptor.reset(descriptor);
            if (securityStatus != ERROR_SUCCESS || ! originalDescriptor || ! originalDacl)
                return reject(L"could not capture the exact destination DACL for restoration");
            std::array<std::byte, SECURITY_MAX_SID_SIZE> sid{};
            DWORD sidSize = static_cast<DWORD>(sid.size());
            if (! CreateWellKnownSid(WinWorldSid, nullptr, sid.data(), &sidSize))
                return reject(L"could not resolve the fixture's Everyone SID");
            EXPLICIT_ACCESSW denial{};
            denial.grfAccessPermissions = FILE_WRITE_ATTRIBUTES;
            denial.grfAccessMode        = DENY_ACCESS;
            denial.grfInheritance       = NO_INHERITANCE;
            denial.Trustee.TrusteeForm  = TRUSTEE_IS_SID;
            denial.Trustee.TrusteeType  = TRUSTEE_IS_WELL_KNOWN_GROUP;
            denial.Trustee.ptstrName    = reinterpret_cast<wchar_t*>(sid.data());
            PACL acl                    = nullptr;
            if (SetEntriesInAclW(1u, &denial, originalDacl, &acl) != ERROR_SUCCESS || ! acl)
                return reject(L"could not construct the attribute-write denial");
            wil::unique_hlocal_ptr<ACL> deniedAcl(acl);
            if (SetSecurityInfo(daclHandle.get(), SE_FILE_OBJECT, DACL_SECURITY_INFORMATION, nullptr, nullptr, acl, nullptr) != ERROR_SUCCESS)
                return reject(L"could not apply the attribute-write denial to the existing destination");
            daclChanged = true;
            const wil::unique_hfile deleteAccess(CreateFileW(destination.c_str(),
                                                             DELETE,
                                                             FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                             nullptr,
                                                             OPEN_EXISTING,
                                                             FILE_FLAG_OPEN_REPARSE_POINT,
                                                             nullptr));
            if (! deleteAccess)
                return reject(L"the destination must still permit delete access");
            const wil::unique_hfile denied(CreateFileW(destination.c_str(),
                                                       FILE_WRITE_ATTRIBUTES,
                                                       FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                       nullptr,
                                                       OPEN_EXISTING,
                                                       FILE_FLAG_OPEN_REPARSE_POINT,
                                                       nullptr));
            if (denied || GetLastError() != ERROR_ACCESS_DENIED)
                return reject(L"the destination must deny the replacement's attribute-write access");
        }

        if (scenario == CollisionCase::ReadOnlyAttributeDenied)
        {
            // The identical file and ACL must allow an ordinary binding while denying a
            // read-only Move cleanup grant. Neither probe changes the file or its DACL.
            constexpr auto ordinary = static_cast<FileSystemBindFlags>(FILESYSTEM_BIND_NO_FOLLOW | FILESYSTEM_BIND_READ_CONTENT |
                                                                       FILESYSTEM_BIND_READ_METADATA | FILESYSTEM_BIND_READ_REVISION | FILESYSTEM_BIND_DELETE);
            {
                const auto probe = FileOperations::BindObjectAuthority(fileSystem.get(), destination.native(), L"local-win32", ordinary);
                if (probe.state != FileOperations::ObjectBindingState::Bound)
                    return reject(L"an ordinary source binding requested unnecessary attribute access");
            }
            const auto cleanupFlags = static_cast<FileSystemBindFlags>(ordinary | FILESYSTEM_BIND_MOVE_SOURCE_CLEANUP);
            const auto denied       = FileOperations::BindObjectAuthority(fileSystem.get(), destination.native(), L"local-win32", cleanupFlags);
            if (denied.status != E_ACCESSDENIED || denied.authority.boundObject || (GetFileAttributesW(destination.c_str()) & FILE_ATTRIBUTE_READONLY) == 0u)
                return reject(L"a denied read-only Move granted cleanup or changed the source");
            AppendLog(L"Read-only access controls passed: ordinary read/delete bind granted, Move cleanup denied, original unchanged.");
        }

        const HRESULT started = operations->AdmitInlineRename(FolderWindow::Pane::Left, fileSystem, source, destination.filename().native(), &taskId);
        if (started != S_OK || taskId == 0u)
            return reject(L"could not admit the actual Inline Rename collision");
        observation->taskId              = taskId;
        cleanupQuiet                     = false;
        FILE_ID_INFO expectedDestination = occupantId;
        uint64_t answered                = 0u;
        size_t questions                 = 0u;
        bool unexpected                  = false;
        const auto finished              = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* task        = operations->FindTask(taskId);
            const auto prompt = TryGetConflictPromptCopy(task);
            if (! task || ! prompt || ! prompt->buttonsPublishable || prompt->metadataLoading || prompt->generation == answered)
                return observation->count == 1u && ! task && ! operations->HasActiveOperations();
            answered = prompt->generation;
            ++questions;
            using Action           = FolderWindow::FileOperationState::Task::ConflictAction;
            const bool correctName = NavigationLocation::EqualsNoCase(prompt->destinationPath, destination.native());
            bool accepted          = false;
            if (scenario == CollisionCase::SwappedBeforeReplace && questions == 1u)
            {
                accepted = correctName && PromptHasAction(prompt.value(), Action::Overwrite) && MoveFileExW(destination.c_str(), displaced.c_str(), 0u) &&
                           WriteFileTextFsIo(io, destination, kSubstitute) && readId(destination, expectedDestination) &&
                           ! sameId(expectedDestination, occupantId) && task->SubmitConflictDecision(answered, Action::Overwrite, false);
            }
            else if (questions == (scenario == CollisionCase::SwappedBeforeReplace ? 2u : 1u))
            {
                accepted = correctName && PromptHasAction(prompt.value(), Action::KeepBoth) &&
                           (scenario == CollisionCase::SwappedBeforeReplace ||
                            (! PromptHasAction(prompt.value(), Action::Overwrite) && ! PromptHasAction(prompt.value(), Action::ReplaceReadOnly))) &&
                           task->SubmitConflictDecision(answered, Action::KeepBoth, false);
            }
            if (! accepted)
            {
                unexpected = true;
                task->RequestCancel();
            }
            return false;
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(8)), .operationName = L"Inline Rename exact collision to Keep Both"});
        if (! finished.conditionMet || unexpected || observation->result != S_OK || questions != (scenario == CollisionCase::SwappedBeforeReplace ? 2u : 1u))
            return reject(L"Inline Rename did not offer Keep Both or reused authority after an occupant swap");
        cleanupQuiet = true;
        held.reset();

        FILE_ID_INFO destinationAfter{};
        FILE_ID_INFO siblingId{};
        std::string destinationBytes;
        std::string siblingBytes;
        const auto completed = state.completedTasks.find(taskId);
        if (! readId(destination, destinationAfter) || ! sameId(destinationAfter, expectedDestination) ||
            ! ReadFileTextFsIo(io, destination, destinationBytes) ||
            destinationBytes != (scenario == CollisionCase::SwappedBeforeReplace ? kSubstitute : kOccupant) || ! readId(sibling, siblingId) ||
            ! sameId(siblingId, sourceId) || ! ReadFileTextFsIo(io, sibling, siblingBytes) || siblingBytes != kIncoming ||
            GetFileAttributesW(source.c_str()) != INVALID_FILE_ATTRIBUTES || completed == state.completedTasks.end() ||
            completed->second.sourceItemResults.size() != 1u || ! completed->second.sourceItemResults.front() ||
            completed->second.sourceItemResults.front()->finalDestinationPath != sibling.native())
            return reject(L"Inline Rename changed an occupant or lost the renamed source's exact identity, bytes, or final path");
        if (scenario == CollisionCase::SwappedBeforeReplace)
        {
            FILE_ID_INFO oldAfter{};
            std::string oldBytes;
            if (! readId(displaced, oldAfter) || ! sameId(oldAfter, occupantId) || ! ReadFileTextFsIo(io, displaced, oldBytes) || oldBytes != kOccupant)
                return reject(L"the previously approved Inline Rename occupant was mutated after the swap");
        }
        if (scenario == CollisionCase::ReadOnlyAttributeDenied && (GetFileAttributesW(destination.c_str()) & FILE_ATTRIBUTE_READONLY) == 0u)
            return reject(L"Keep Both cleared the existing destination's read-only protection");
        if (! restoreAcl())
            return reject(L"could not restore the fixture's original DACL");
    }
    if (! restorePresentation())
        return reject(L"restored presentation settings did not reach their quiet point");
    restorePresentationGuard.release();
    return GetForegroundWindow() == foreground;
}
