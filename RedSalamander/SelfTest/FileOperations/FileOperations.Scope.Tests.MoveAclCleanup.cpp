// Included by the ENABLE_TESTS File Operations coordinator.
[[nodiscard]] bool RunFileOpsCrossVolumeMoveAclCase(SelfTestState& state, std::wstring& unavailable, bool inspectMetadata) noexcept
{
    using State              = FolderWindow::FileOperationState;
    using Task               = State::Task;
    using Pane               = FolderWindow::Pane;
    constexpr HRESULT denied = HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    constexpr DWORD shareAll = FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE;
    const auto reject        = [](std::wstring_view reason) noexcept
    {
        AppendLog(std::format(L"I69 cross-volume F6 ACL: {}", reason));
        return false;
    };

    std::array<wchar_t, 16> sourceFs{};
    const auto sourceDrive = state.tempRoot.root_path();
    if (! GetVolumeInformationW(sourceDrive.c_str(), nullptr, 0u, nullptr, nullptr, nullptr, sourceFs.data(), static_cast<DWORD>(sourceFs.size())) ||
        _wcsicmp(sourceFs.data(), L"NTFS") != 0)
    {
        unavailable = L"the ACL witness requires an NTFS source sandbox";
        return false;
    }
    const auto alternate = TryCreateAlternateWritableVolumeSelfTestRoot(state.tempRoot, unavailable);
    if (! alternate)
        return false;

    const auto root         = state.tempRoot / std::format(L"i69-f6-{}-{}", inspectMetadata ? L"metadata" : L"attributes", GetTickCount64());
    const auto sourceRoot   = root / L"source";
    const auto destination  = alternate.value() / root.filename();
    bool passed             = false;
    const auto clean        = wil::scope_exit([&]() noexcept
    {
        if (! passed)
        {
            state.retainTempRootOnFailure = true;
            return;
        }
        const bool sourceClean      = SelfTest::RemoveAll(root);
        const bool destinationClean = SelfTest::RemoveAll(alternate.value());
        if (destinationClean)
            PruneEmptyAlternateVolumeSandboxParents(alternate.value());
        if (! sourceClean || ! destinationClean)
            state.retainTempRootOnFailure = true;
    });
    const auto sourceVolume = TryGetVolumeGuidPathForPath(state.tempRoot);
    const auto targetVolume = TryGetVolumeGuidPathForPath(alternate.value());
    std::array<wchar_t, 16> targetFs{};
    if (! sourceVolume || ! targetVolume || sourceVolume == targetVolume ||
        ! GetVolumeInformationW(alternate->root_path().c_str(), nullptr, 0u, nullptr, nullptr, nullptr, targetFs.data(), static_cast<DWORD>(targetFs.size())))
        return reject(L"the two sandbox paths did not resolve to distinct fixed volumes");
    AppendLog(std::format(L"I69 F6 volume pair: {} {} -> {} {}.", sourceFs.data(), sourceVolume.value(), targetFs.data(), targetVolume.value()));

    auto* const folder     = TryGetFolderWindow(state.mainWindow);
    auto* const operations = state.fileOps;
    if (! folder || ! operations || ! CancelOutstandingSelfTestOperations(operations))
        return reject(L"the hosted Local task was not idle");
    RedSalamander::TestSupport::ScopedWindowActivationBlocker activation;
    if (! RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread() && ! activation.Start())
        return reject(L"the no-activation guard was unavailable");
    const HWND foreground       = GetForegroundWindow();
    const auto oldLeft          = folder->GetCurrentPath(Pane::Left);
    const auto oldRight         = folder->GetCurrentPath(Pane::Right);
    const auto oldPane          = folder->GetActivePane();
    const auto oldConfirmations = g_settings.confirmations;
    const auto autoAccept       = HostGetAutoAcceptPrompts();
    const auto promptOverride   = HostGetTestPromptResultOverride();
    const auto restorePane      = wil::scope_exit([&]() noexcept
    {
        if (oldLeft)
            folder->SetFolderPath(Pane::Left, oldLeft.value());
        if (oldRight)
            folder->SetFolderPath(Pane::Right, oldRight.value());
        folder->SetActivePane(oldPane);
        g_settings.confirmations = oldConfirmations;
        HostSetAutoAcceptPrompts(autoAccept);
        HostSetTestPromptResultOverride(promptOverride);
    });
    ThroughputCaseScope scope(state, operations);
    auto& settings              = EnsureFileOperationsSettingsForSelfTest();
    const auto oldTransferLimit = settings.maxParallelTransfers;
    if (inspectMetadata)
    {
        settings.maxParallelTransfers = 1u;
        folder->ApplyFileOperationSettings();
        operations->SetAutoDismissSuccess(false);
    }
    const auto restoreTransferLimit = wil::scope_exit([&]() noexcept
    {
        if (inspectMetadata)
        {
            settings.maxParallelTransfers = oldTransferLimit;
            folder->ApplyFileOperationSettings();
        }
    });
    settings.verifyAfterCopy        = true;
    if (! g_settings.confirmations)
        g_settings.confirmations.emplace();
    g_settings.confirmations->confirmOn.move = false;
    HostSetAutoAcceptPrompts(false);
    HostClearTestPromptResultOverride();

    const auto ordinary                     = sourceRoot / L"01-ordinary.bin";
    const auto readOnly                     = sourceRoot / L"02-read-only.bin";
    const auto retrySource                  = sourceRoot / L"03-retry-control.bin";
    const auto ordinaryOutput               = destination / ordinary.filename();
    const auto readOnlyOutput               = destination / readOnly.filename();
    const auto retryOutput                  = destination / retrySource.filename();
    const auto metadataSource               = sourceRoot / L"02-metadata-denied.bin";
    const auto metadataOutput               = destination / metadataSource.filename();
    const auto metadataStream               = std::filesystem::path(metadataSource.native() + L":F24-proof");
    constexpr std::string_view ordinaryText = "ordinary F6 source";
    constexpr std::string_view readOnlyText = "read-only F6 source with attribute-write access denied";
    constexpr std::string_view retryText    = "F6 source for the known refusal at the removal stage";
    constexpr std::string_view metadataText = "F24 original data";
    constexpr std::string_view streamText   = "F24 alternate stream data";
    if (! RecreateEmptyDirectory(sourceRoot) || ! RecreateEmptyDirectory(destination) || ! SelfTest::WriteTextFile(ordinary, ordinaryText))
        return reject(L"the disposable F6 roots or ordinary fixture could not be seeded");
    if (inspectMetadata)
    {
        if (! SelfTest::WriteTextFile(metadataSource, metadataText) || ! SelfTest::WriteTextFile(metadataStream, streamText))
            return reject(L"the F24 original or its named stream could not be seeded");
    }
    else if (! SelfTest::WriteTextFile(readOnly, readOnlyText) || ! SelfTest::WriteTextFile(retrySource, retryText) ||
             ! SetFileAttributesW(readOnly.c_str(), FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_ARCHIVE) ||
             ! SetFileAttributesW(retrySource.c_str(), FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_ARCHIVE))
    {
        return reject(L"the two read-only F6 fixtures could not be seeded");
    }

    const auto sameId = [](const FILE_ID_INFO& left, const FILE_ID_INFO& right) noexcept
    { return left.VolumeSerialNumber == right.VolumeSerialNumber && std::ranges::equal(left.FileId.Identifier, right.FileId.Identifier); };
    const auto absent = [](const std::filesystem::path& path) noexcept
    { return GetFileAttributesW(path.c_str()) == INVALID_FILE_ATTRIBUTES && GetLastError() == ERROR_FILE_NOT_FOUND; };
    struct Proof
    {
        FILE_ID_INFO id{};
        FILE_BASIC_INFO basic{};
        std::string bytes;
    };
    const auto proveFile = [&](const std::filesystem::path& path) noexcept -> std::optional<Proof>
    {
        const wil::unique_hfile file(
            CreateFileW(path.c_str(), FILE_READ_ATTRIBUTES | FILE_READ_DATA, shareAll, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
        Proof observed;
        std::array<char, 256> bytes{};
        DWORD read = 0u;
        if (! file || ! GetFileInformationByHandleEx(file.get(), FileIdInfo, &observed.id, sizeof(observed.id)) ||
            ! GetFileInformationByHandleEx(file.get(), FileBasicInfo, &observed.basic, sizeof(observed.basic)) ||
            (observed.basic.FileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0u ||
            ! ReadFile(file.get(), bytes.data(), static_cast<DWORD>(bytes.size()), &read, nullptr) || read == bytes.size())
            return std::nullopt;
        observed.bytes.assign(bytes.data(), read);
        return observed;
    };
    const auto hasBytes    = [](const std::optional<Proof>& observed, std::string_view expected) noexcept { return observed && observed->bytes == expected; };
    const auto readOnlyBit = [](const std::optional<Proof>& observed) noexcept
    { return observed && (observed->basic.FileAttributes & FILE_ATTRIBUTE_READONLY) != 0u; };

    struct SavedDacl
    {
        std::filesystem::path path;
        FILE_ID_INFO id{};
        wil::unique_hlocal_ptr<void> owner;
        PACL original              = nullptr;
        SECURITY_INFORMATION scope = DACL_SECURITY_INFORMATION;
        bool changed               = false;
    };
    std::array<SavedDacl, 3> permissions;
    const auto restoreDacls = [&]() noexcept
    {
        if (! CancelOutstandingSelfTestOperations(operations))
            return false;
        for (auto& permission : permissions)
        {
            if (! permission.changed || absent(permission.path))
                continue;
            const wil::unique_hfile file(CreateFileW(permission.path.c_str(),
                                                     FILE_READ_ATTRIBUTES | READ_CONTROL | WRITE_DAC,
                                                     shareAll,
                                                     nullptr,
                                                     OPEN_EXISTING,
                                                     FILE_FLAG_OPEN_REPARSE_POINT,
                                                     nullptr));
            FILE_ID_INFO current{};
            if (! file || ! GetFileInformationByHandleEx(file.get(), FileIdInfo, &current, sizeof(current)) || ! sameId(current, permission.id) ||
                SetSecurityInfo(file.get(), SE_FILE_OBJECT, permission.scope, nullptr, nullptr, permission.original, nullptr) != ERROR_SUCCESS)
                return false;
            PSECURITY_DESCRIPTOR descriptor = nullptr;
            PACL restored                   = nullptr;
            const DWORD result = GetSecurityInfo(file.get(), SE_FILE_OBJECT, DACL_SECURITY_INFORMATION, nullptr, nullptr, &restored, nullptr, &descriptor);
            const wil::unique_hlocal_ptr<void> hold(descriptor);
            if (result != ERROR_SUCCESS || ! restored || restored->AclSize != permission.original->AclSize ||
                std::memcmp(restored, permission.original, restored->AclSize) != 0)
                return false;
            permission.changed = false;
        }
        return true;
    };
    const auto restoreAclsOnExit = wil::scope_exit([&]() noexcept
    {
        if (! restoreDacls())
        {
            passed = false;
            AppendLog(L"I69 F6 ACL restore failed; the disposable run was retained.");
        }
    });
    const auto denyAccess        = [&](const std::filesystem::path& path, DWORD deniedRight, SavedDacl& permission) noexcept
    {
        permission.path = path;
        wil::unique_hfile file(CreateFileW(
            path.c_str(), FILE_READ_ATTRIBUTES | READ_CONTROL | WRITE_DAC, shareAll, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
        PSECURITY_DESCRIPTOR raw = nullptr;
        if (! file || ! GetFileInformationByHandleEx(file.get(), FileIdInfo, &permission.id, sizeof(permission.id)) ||
            GetSecurityInfo(file.get(), SE_FILE_OBJECT, DACL_SECURITY_INFORMATION, nullptr, nullptr, &permission.original, nullptr, &raw) != ERROR_SUCCESS)
            return false;
        permission.owner.reset(raw);
        SECURITY_DESCRIPTOR_CONTROL control{};
        DWORD revision = 0u;
        if (! permission.original || ! GetSecurityDescriptorControl(permission.owner.get(), &control, &revision))
            return false;
        permission.scope |= (control & SE_DACL_PROTECTED) != 0u ? PROTECTED_DACL_SECURITY_INFORMATION : UNPROTECTED_DACL_SECURITY_INFORMATION;
        std::array<std::byte, SECURITY_MAX_SID_SIZE> sid{};
        DWORD sidSize = static_cast<DWORD>(sid.size());
        if (! CreateWellKnownSid(WinWorldSid, nullptr, sid.data(), &sidSize))
            return false;
        EXPLICIT_ACCESSW entry{};
        entry.grfAccessPermissions = deniedRight;
        entry.grfAccessMode        = DENY_ACCESS;
        entry.grfInheritance       = NO_INHERITANCE;
        entry.Trustee.TrusteeForm  = TRUSTEE_IS_SID;
        entry.Trustee.TrusteeType  = TRUSTEE_IS_WELL_KNOWN_GROUP;
        entry.Trustee.ptstrName    = reinterpret_cast<wchar_t*>(sid.data());
        PACL replacement           = nullptr;
        const DWORD aclResult      = SetEntriesInAclW(1u, &entry, permission.original, &replacement);
        const wil::unique_hlocal_ptr<ACL> hold(replacement);
        if (aclResult != ERROR_SUCCESS || ! hold ||
            SetSecurityInfo(file.get(), SE_FILE_OBJECT, permission.scope, nullptr, nullptr, hold.get(), nullptr) != ERROR_SUCCESS)
            return false;
        permission.changed = true;
        file.reset();
        const wil::unique_hfile deleteAccess(
            CreateFileW(path.c_str(), DELETE | FILE_READ_ATTRIBUTES, shareAll, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
        const wil::unique_hfile restrictedAccess(
            CreateFileW(path.c_str(), deniedRight, shareAll, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
        const DWORD accessError = restrictedAccess ? ERROR_SUCCESS : GetLastError();
        AppendLog(std::format(L"I69 F6 ACL {}: DELETE={}, requested access=0x{:X}, error={}.",
                              path.filename().native(),
                              static_cast<bool>(deleteAccess),
                              deniedRight,
                              accessError));
        return deleteAccess && ! restrictedAccess && accessError == ERROR_ACCESS_DENIED;
    };
    if (! inspectMetadata && (! denyAccess(ordinary, FILE_WRITE_ATTRIBUTES, permissions[0]) || ! denyAccess(readOnly, FILE_WRITE_ATTRIBUTES, permissions[1])))
        return reject(L"the NTFS ACL did not grant Delete and deny attribute writes on both originals");

    const auto containsOnly = [](const auto& directory, auto expected) noexcept
    {
        std::error_code error;
        std::vector<std::filesystem::path> observed;
        for (std::filesystem::directory_iterator item(directory, error), end; ! error && item != end; item.increment(error))
            observed.push_back(item->path());
        return ! error && std::ranges::is_permutation(observed, expected);
    };

    folder->SetFolderPath(Pane::Left, sourceRoot);
    folder->SetFolderPath(Pane::Right, destination);
    folder->SetActivePane(Pane::Left);
    const auto startF6 = [&](std::span<const std::filesystem::path> paths) noexcept -> std::optional<uint64_t>
    {
        const auto ready = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            return CurrentPanePathEquals(folder, Pane::Left, sourceRoot) && CurrentPanePathEquals(folder, Pane::Right, destination) &&
                   std::ranges::all_of(paths, [&](const auto& path) { return folder->DebugHasItemDisplayName(Pane::Left, path.filename().native()); });
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(10)), .operationName = L"owned NTFS and alternate F6 pane listings"});
        if (! ready.conditionMet || operations->HasActiveOperations())
            return std::nullopt;
        folder->SetPaneSelectionByDisplayNamePredicate(Pane::Left, [&](std::wstring_view name) noexcept {
            return std::ranges::any_of(paths, [&](const auto& path) { return path.filename().native() == name; });
        }, true);
        const auto targets = folder->DebugGetPaneCommandTargetPathsForSelfTest(Pane::Left);
        if (inspectMetadata ? ! std::ranges::equal(targets, paths) : ! std::ranges::is_permutation(targets, paths))
            return std::nullopt;
        SendMessageW(state.mainWindow, WM_COMMAND, MAKEWPARAM(IDM_PANE_MOVE_TO_OTHER, 0), 0);
        std::vector<Task*> active;
        operations->CollectTasks(active);
        if (active.size() != 1u || active.front()->GetOperation() != FILESYSTEM_MOVE)
            return std::nullopt;
        scope.tasks.push_back(active.front()->GetId());
        return active.front()->GetId();
    };
    const auto waitForCompletion = [&](uint64_t id, uint64_t acceptedGeneration = 0u) noexcept
    {
        const auto done = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* const task        = operations->FindTask(id);
            const auto stillWaiting = TryGetConflictPromptCopy(task);
            if (stillWaiting && stillWaiting->generation != acceptedGeneration)
                task->RequestCancel();
            return state.completedTasks.contains(id) && operations->FindTask(id) == nullptr;
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(40)), .operationName = L"complete F6 after source cleanup"});
        if (! done.conditionMet)
            AppendLog(done.timeoutDiagnostic);
        return done.conditionMet;
    };

    if (inspectMetadata)
    {
        const auto initialOriginal = proveFile(metadataSource);
        if (! hasBytes(initialOriginal, metadataText) || ! hasBytes(proveFile(metadataStream), streamText))
            return reject(L"the F24 original or named stream was unreadable before the Move");
        if (! ArmFileOpsBridgeMetadataInspectionPauseForSelfTest(metadataSource.native()))
            return reject(L"the exact source metadata inspection could not be paused");
        const auto releaseInspection = wil::scope_exit([]() noexcept { ReleaseFileOpsBridgeMetadataInspectionPauseForSelfTest(); });
        const auto metadataTask      = startF6(std::array{ordinary, metadataSource});
        if (! metadataTask)
            return reject(L"the ordered two-file F24 Move was not admitted");

        const auto atInspection = RedSalamander::TestSupport::PumpMessagesUntil([&]() noexcept {
            return HasFileOpsBridgeMetadataInspectionPauseEnteredForSelfTest(metadataTask.value()) || state.completedTasks.contains(metadataTask.value());
        }, {.timeout = SelfTest::Scale(std::chrono::seconds(30)), .operationName = L"F24 second source bound after first Move"});
        auto* const task        = operations->FindTask(metadataTask.value());
        const bool atGate       = atInspection.conditionMet && HasFileOpsBridgeMetadataInspectionPauseEnteredForSelfTest(metadataTask.value());
        const bool firstMoved   = atGate && task && absent(ordinary) && hasBytes(proveFile(ordinaryOutput), ordinaryText) &&
                                  task->_perf.bridgeStageCreateCount.load(std::memory_order_acquire) == 1u &&
                                  task->_perf.bridgePublicationCount.load(std::memory_order_acquire) == 1u;
        if (! firstMoved || ! containsOnly(destination, std::array{ordinaryOutput}) || ! denyAccess(metadataSource, FILE_READ_EA, permissions[0]) ||
            ! hasBytes(proveFile(metadataSource), metadataText) || ! hasBytes(proveFile(metadataStream), streamText))
        {
            if (task)
                task->RequestCancel();
            return reject(L"the first publication or the real ACL denial with readable data and stream was not established");
        }
        AppendLog(L"I69 F24: first source removed and first verified copy present before applying the metadata denial. Original data and stream are readable.");
        ReleaseFileOpsBridgeMetadataInspectionPauseForSelfTest();
        if (! waitForCompletion(metadataTask.value()))
            return reject(L"the F24 Move did not reach a terminal result");

        const auto& result = state.completedTasks.at(metadataTask.value());
        const auto summary = FindNotesCompletedSummary(operations, metadataTask.value());
        FileOperationsPopupInternal::TaskSnapshot card{};
        const auto original = proveFile(metadataSource);
        const bool sourceExact =
            hasBytes(original, metadataText) && sameId(original->id, initialOriginal->id) && hasBytes(proveFile(metadataStream), streamText);
        const bool diskExact        = sourceExact && absent(ordinary) && hasBytes(proveFile(ordinaryOutput), ordinaryText) && absent(metadataOutput) &&
                                      containsOnly(sourceRoot, std::array{metadataSource}) && containsOnly(destination, std::array{ordinaryOutput}) &&
                                      containsOnly(alternate.value(), std::array{destination});
        const bool inspectionDenied = summary && std::ranges::any_of(summary->issueDiagnostics,
                                                                     [&](const auto& issue)
        {
            return issue.category == L"bridge.metadata.inspect" && issue.status == denied &&
                   issue.userText.messageId == IDS_FILEOPS_DIAG_SOURCE_METADATA_UNAVAILABLE &&
                   std::filesystem::path(issue.sourcePath).filename() == metadataSource.filename() &&
                   std::filesystem::path(issue.destinationPath).filename() == metadataOutput.filename();
        });
        const bool typedExact       = result.sourceItemResults.size() == 2u && result.sourceItemResults[0] && result.sourceItemResults[1] &&
                                      result.sourceItemResults[0]->sourceDisposition == FileOperations::SourceDisposition::Removed &&
                                      result.sourceItemResults[0]->publication == FileOperations::PublicationState::Published &&
                                      result.sourceItemResults[1]->status == denied &&
                                      result.sourceItemResults[1]->completion == FileOperations::ItemCompletion::Failed &&
                                      result.sourceItemResults[1]->sourceDisposition == FileOperations::SourceDisposition::Retained &&
                                      (result.sourceItemResults[1]->publication == FileOperations::PublicationState::NotAttempted ||
                                       result.sourceItemResults[1]->publication == FileOperations::PublicationState::NotPublished) &&
                                      (result.sourceItemResults[1]->ownedStageDisposition == FileOperations::OwnedStageDisposition::NotApplicable ||
                                       result.sourceItemResults[1]->ownedStageDisposition == FileOperations::OwnedStageDisposition::NotCreated);
        const auto movedText        = FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_MOVED, 1u);
        const auto failedText       = FormatStringResource(nullptr, IDS_FMT_FILEOPS_WORK_FAILED, 1u);
        const auto expected         = FormatEmbeddedStringResource(nullptr, IDS_FMT_FILEOPS_TERMINAL_FACT_JOIN, movedText, failedText);
        const bool cardMatches = summary && TryGetPopupTaskSnapshot(operations, metadataTask.value(), card) && card.finished &&
                                 card.completedSummaryProjected && card.resultSummary == expected && summary->resultSummary == expected &&
                                 summary->failedItemCount == 1u && card.verifiedItemCount == 1u && card.publishedItemCount == 1u &&
                                 card.removedSourceCount == 1u && card.retainedSourceCount == 1u && card.skippedItemCount == 0u && card.hasProjectableIssues &&
                                 ! card.hasIndeterminateResult;
        AppendLog(std::format(L"I69 F24: originalAndStreamExact={} diskExact={} inspectionDenied={} typedExact={} stages={} prompts={} status=0x{:08X}.",
                              sourceExact,
                              diskExact,
                              inspectionDenied,
                              typedExact,
                              result.bridgeStageCreateCount,
                              result.conflictPromptCount,
                              static_cast<unsigned long>(result.hr)));
        AppendLog(std::format(L"I69 F24 card: '{}' published={} removed={} retained={} verified={} exact={}.",
                              card.resultSummary,
                              card.publishedItemCount,
                              card.removedSourceCount,
                              card.retainedSourceCount,
                              card.verifiedItemCount,
                              cardMatches));
        if (! diskExact || ! inspectionDenied || ! typedExact || ! cardMatches || ! FAILED(result.hr) || result.bridgeStageCreateCount != 1u ||
            result.conflictPromptCount != 0u || GetForegroundWindow() != foreground || ! restoreDacls())
            return reject(L"F24 did not prove the real metadata failure, mixed result and unpublished second target");
        AppendLog(L"I69 F24: no second destination or stage created, original DACL restored.");
        passed = true;
        return true;
    }

    const auto aclTask = startF6(std::array{ordinary, readOnly});
    if (! aclTask || ! waitForCompletion(aclTask.value()))
        return reject(L"the two-file ACL F6 command did not complete");
    const auto& aclResult = state.completedTasks.at(aclTask.value());
    const auto aclSummary = FindNotesCompletedSummary(operations, aclTask.value());
    FileOperationsPopupInternal::TaskSnapshot aclCard{};
    const bool capturedAclCard   = TryGetPopupTaskSnapshot(operations, aclTask.value(), aclCard);
    const auto original          = proveFile(readOnly);
    const auto deliveredReadOnly = proveFile(readOnlyOutput);
    const bool ordinaryMoved     = absent(ordinary) && hasBytes(proveFile(ordinaryOutput), ordinaryText);
    const bool readOnlyKept      = hasBytes(original, readOnlyText) && readOnlyBit(original) && sameId(original->id, permissions[1].id) &&
                                   hasBytes(deliveredReadOnly, readOnlyText) && readOnlyBit(deliveredReadOnly);
    const bool denialReported    = aclSummary && std::ranges::any_of(aclSummary->issueDiagnostics,
                                                                     [&](const auto& issue)
    {
        return issue.category == L"bridge.move.sourceRetained" && issue.status == denied &&
               issue.userText.messageId == IDS_FILEOPS_RETAINED_SOURCE_ACCESS_DENIED &&
               std::filesystem::path(issue.sourcePath).filename() == readOnly.filename();
    });
    const bool aclCardMatches    = aclSummary && capturedAclCard && aclCard.finished && aclCard.completedSummaryProjected && aclCard.publishedItemCount == 2u &&
                                   aclCard.removedSourceCount == 1u && aclCard.retainedSourceCount == 1u && aclSummary->verifiedItemCount == 2u &&
                                   aclSummary->resultSummaryResourceId == IDS_FILEOPS_RESULT_COPIED_SOURCE_KEPT &&
                                   aclSummary->resultSummary == aclCard.resultSummary && aclCard.errorCount == 0u && aclCard.hasProjectableIssues;
    AppendLog(std::format(L"I69 F6 ACL result: ordinaryMoved={}, readOnlyExact={}, denial={}, prompts={}, writes={}.",
                          ordinaryMoved,
                          readOnlyKept,
                          denialReported,
                          aclResult.conflictPromptCount,
                          aclResult.bridgeStageCreateCount));
    AppendLog(std::format(L"I69 F6 ACL card: '{}' published={} removed={} retained={} exact={} status=0x{:08X}.",
                          aclCard.resultSummary,
                          aclCard.publishedItemCount,
                          aclCard.removedSourceCount,
                          aclCard.retainedSourceCount,
                          aclCardMatches,
                          static_cast<unsigned long>(aclResult.hr)));
    if (! ordinaryMoved || ! readOnlyKept || ! denialReported || ! aclCardMatches || FAILED(aclResult.hr) || aclResult.conflictPromptCount != 0u ||
        aclResult.bridgeStageCreateCount != 2u)
        return reject(L"the ACL-denied F6 result or card disagreed with its exact disk effects");

    // The real denial above prevents acquiring removal authority. Qualify Retry
    // on a separate read-only file whose exact bound removal can safely proceed.
    SetFileOpsManagedCleanupKnownNonCommitForSelfTest(denied, 1u);
    const auto resetInjection = wil::scope_exit([]() noexcept { SetFileOpsManagedCleanupKnownNonCommitForSelfTest(S_OK, 0u); });
    const auto retryTask      = startF6(std::array{retrySource});
    if (! retryTask)
        return reject(L"the F6 cleanup-retry control was not admitted");
    const auto pending = RedSalamander::TestSupport::PumpMessagesUntil(
        [&]() noexcept
    {
        const auto prompt = TryGetConflictPromptCopy(operations->FindTask(retryTask.value()));
        return (prompt && prompt->buttonsPublishable && ! prompt->metadataLoading) || state.completedTasks.contains(retryTask.value());
    },
        {.timeout = SelfTest::Scale(std::chrono::seconds(30)), .operationName = L"already-published F6 Retry removal decision"});
    auto* const task                = operations->FindTask(retryTask.value());
    const auto question             = TryGetConflictPromptCopy(task);
    const auto sourceAtRetry        = proveFile(retrySource);
    const auto deliveredBeforeRetry = proveFile(retryOutput);
    if (! pending.conditionMet || ! task || ! question || question->bucket != Task::ConflictBucket::AccessDenied || question->status != denied ||
        ! question->decisionScope.removalOnly || question->applyToAllEligible || ! PromptHasAction(*question, Task::ConflictAction::Retry) ||
        FileOperations::FormatConflictActionLabel(Task::ConflictAction::Retry, question->bucket, FILESYSTEM_MOVE, true) !=
            LoadStringResource(nullptr, IDS_FILEOPS_RETRY_REMOVAL) ||
        ! hasBytes(sourceAtRetry, retryText) || ! readOnlyBit(sourceAtRetry) || ! hasBytes(deliveredBeforeRetry, retryText))
        return reject(L"the once-published control did not offer the scoped Retry removal action");
    const auto writesAtPrompt       = task->_perf.bridgeStageCreateCount.load(std::memory_order_acquire);
    const auto publicationsAtPrompt = task->_perf.bridgePublicationCount.load(std::memory_order_acquire);
    if (writesAtPrompt != 1u || publicationsAtPrompt != 1u || ! task->SubmitConflictDecision(question->generation, Task::ConflictAction::Retry, false) ||
        ! waitForCompletion(retryTask.value(), question->generation))
        return reject(L"the removal-only permission retry was not executed");

    const auto& retryResult        = state.completedTasks.at(retryTask.value());
    const auto deliveredAfterRetry = proveFile(retryOutput);
    const bool stableOutput        = hasBytes(deliveredAfterRetry, retryText) && sameId(deliveredBeforeRetry->id, deliveredAfterRetry->id) &&
                                     deliveredBeforeRetry->basic.CreationTime.QuadPart == deliveredAfterRetry->basic.CreationTime.QuadPart &&
                                     deliveredBeforeRetry->basic.LastWriteTime.QuadPart == deliveredAfterRetry->basic.LastWriteTime.QuadPart &&
                                     deliveredBeforeRetry->basic.ChangeTime.QuadPart == deliveredAfterRetry->basic.ChangeTime.QuadPart &&
                                     deliveredBeforeRetry->basic.FileAttributes == deliveredAfterRetry->basic.FileAttributes;
    const auto retrySummary        = FindNotesCompletedSummary(operations, retryTask.value());
    FileOperationsPopupInternal::TaskSnapshot retryCard{};
    const bool retryCardMatches = retrySummary && TryGetPopupTaskSnapshot(operations, retryTask.value(), retryCard) && retryCard.finished &&
                                  retryCard.completedSummaryProjected && retrySummary->resultSummaryResourceId == IDS_FILEOPS_RESULT_MOVED &&
                                  retryCard.resultSummary == retrySummary->resultSummary && retryCard.publishedItemCount == 1u &&
                                  retryCard.removedSourceCount == 1u && retryCard.retainedSourceCount == 0u && retryCard.errorCount == 0u;
    const auto attempts         = TakeFileOpsManagedCleanupKnownNonCommitAttemptsForSelfTest();
    AppendLog(std::format(L"I69 F6 Retry removal: originalGone={}, destinationExact={}, writersBefore={}, writersFinal={}, refusedAttempts={}.",
                          absent(retrySource),
                          stableOutput,
                          writesAtPrompt,
                          retryResult.bridgeStageCreateCount,
                          attempts));
    AppendLog(std::format(L"I69 F6 Retry card: '{}' removed={} retained={} exact={} status=0x{:08X}.",
                          retryCard.resultSummary,
                          retryCard.removedSourceCount,
                          retryCard.retainedSourceCount,
                          retryCardMatches,
                          static_cast<unsigned long>(retryResult.hr)));
    if (retryResult.hr != S_OK || retryResult.conflictPromptCount != 1u || retryResult.bridgeStageCreateCount != writesAtPrompt || attempts != 1u ||
        ! stableOutput || ! absent(retrySource) || ! retryCardMatches || GetForegroundWindow() != foreground)
        return reject(L"the removal Retry repeated Copy or disagreed with the measured result");

    if (! containsOnly(sourceRoot, std::array{readOnly}) || ! containsOnly(destination, std::array{ordinaryOutput, readOnlyOutput, retryOutput}) ||
        ! containsOnly(alternate.value(), std::array{destination}) || ! restoreDacls())
        return reject(L"the fixture had an unexpected file or the original DACL could not be restored");
    AppendLog(L"I69 F6 ACL and Retry: exact fixture inventories, no staging residue, surviving original DACL restored.");

    // Exercise native Permanent Delete separately from the Managed Move cleanup grant.
    permissions                = {};
    const auto deleteRoot      = root / L"permanent-delete";
    const auto deleteOrdinary  = deleteRoot / L"ordinary.bin";
    const auto deleteWithGrant = deleteRoot / L"ordinary-with-readonly-grant.bin";
    const auto deleteReadOnly  = deleteRoot / L"readonly.bin";
    if (! RecreateEmptyDirectory(deleteRoot) || ! SelfTest::WriteTextFile(deleteOrdinary, ordinaryText) ||
        ! SelfTest::WriteTextFile(deleteWithGrant, ordinaryText) || ! SelfTest::WriteTextFile(deleteReadOnly, readOnlyText) ||
        ! SetFileAttributesW(deleteReadOnly.c_str(), FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_ARCHIVE) ||
        ! denyAccess(deleteOrdinary, FILE_WRITE_ATTRIBUTES, permissions[0]) || ! denyAccess(deleteWithGrant, FILE_WRITE_ATTRIBUTES, permissions[1]) ||
        ! denyAccess(deleteReadOnly, FILE_WRITE_ATTRIBUTES, permissions[2]))
        return reject(L"the native Permanent Delete fixtures could not grant Delete and deny attribute writes");

    const auto originalReadOnly  = proveFile(deleteReadOnly);
    const HRESULT ordinaryHr     = state.fsLocal->DeleteItem(deleteOrdinary.c_str(), FILESYSTEM_FLAG_NONE);
    constexpr auto readonlyGrant = FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY;
    const HRESULT withGrantHr    = state.fsLocal->DeleteItem(deleteWithGrant.c_str(), readonlyGrant);
    const HRESULT unapprovedHr   = state.fsLocal->DeleteItem(deleteReadOnly.c_str(), FILESYSTEM_FLAG_NONE);
    const HRESULT approvedHr     = state.fsLocal->DeleteItem(deleteReadOnly.c_str(), readonlyGrant);
    const auto survivor          = proveFile(deleteReadOnly);
    AppendLog(std::format(L"I71 native Permanent Delete ACL: ordinary=0x{:08X}, ordinary with read-only grant=0x{:08X}, "
                          L"read-only without grant=0x{:08X}, read-only with denied attribute writes=0x{:08X}.",
                          static_cast<unsigned long>(ordinaryHr),
                          static_cast<unsigned long>(withGrantHr),
                          static_cast<unsigned long>(unapprovedHr),
                          static_cast<unsigned long>(approvedHr)));
    if (ordinaryHr != S_OK || withGrantHr != S_OK || ! absent(deleteOrdinary) || ! absent(deleteWithGrant) || unapprovedHr != denied || approvedHr != denied ||
        ! originalReadOnly || ! hasBytes(survivor, readOnlyText) || ! readOnlyBit(survivor) || ! sameId(originalReadOnly->id, survivor->id))
        return reject(L"native Permanent Delete confused Delete access with attribute-write access");

    // The task keeps its bound source through both questions. Exercise that path as well as the direct provider call.
    const auto runExactReadOnlyDelete = [&](const std::filesystem::path& path, bool expectDenial) noexcept
    {
        const auto deleteTask =
            StartFileOperationAndGetId(operations, FILESYSTEM_DELETE, Pane::Left, std::nullopt, state.fsLocal, {path}, {}, FILESYSTEM_FLAG_RECURSIVE, false);
        if (! deleteTask)
            return reject(L"the exact read-only Permanent Delete task was not admitted");
        const uint64_t id = deleteTask.value();
        scope.tasks.push_back(id);
        uint64_t answeredGeneration    = 0u;
        unsigned int permanentConsents = 0u;
        unsigned int readOnlyConsents  = 0u;
        unsigned int accessDenials     = 0u;
        bool unexpectedDecision        = false;
        const auto done                = RedSalamander::TestSupport::PumpMessagesUntil(
            [&]() noexcept
        {
            auto* const task  = operations->FindTask(id);
            const auto prompt = TryGetConflictPromptCopy(task);
            if (task && prompt && ! prompt->metadataLoading && prompt->buttonsPublishable && prompt->generation != answeredGeneration)
            {
                answeredGeneration          = prompt->generation;
                Task::ConflictAction action = Task::ConflictAction::Cancel;
                if (prompt->bucket == Task::ConflictBucket::PermanentDeleteConfirmation && permanentConsents == 0u)
                {
                    ++permanentConsents;
                    action = Task::ConflictAction::PermanentDelete;
                }
                else if (prompt->sourcePath == path.native() && prompt->status == denied && prompt->bucket == Task::ConflictBucket::ReadOnlyRegularFile &&
                         permanentConsents == 1u && readOnlyConsents == 0u)
                {
                    ++readOnlyConsents;
                    action = Task::ConflictAction::DeleteReadOnly;
                }
                else if (expectDenial && prompt->sourcePath == path.native() && prompt->status == denied &&
                         prompt->bucket == Task::ConflictBucket::AccessDenied && readOnlyConsents == 1u && accessDenials == 0u)
                {
                    ++accessDenials;
                    action = Task::ConflictAction::Skip;
                }
                if (action == Task::ConflictAction::Cancel || ! PromptHasAction(*prompt, action) ||
                    ! task->SubmitConflictDecision(prompt->generation, action, false))
                {
                    unexpectedDecision = true;
                    task->RequestCancel();
                }
            }
            return state.completedTasks.contains(id) && operations->FindTask(id) == nullptr;
        },
            {.timeout = SelfTest::Scale(std::chrono::seconds(12)), .operationName = L"exact read-only Permanent Delete ACL consent"});

        const auto completion = state.completedTasks.find(id);
        const auto summary    = FindNotesCompletedSummary(operations, id);
        const HRESULT result  = completion != state.completedTasks.end() ? completion->second.hr : E_PENDING;
        AppendLog(std::format(L"I71 exact read-only Delete ACL {}: permanentConsents={} readonlyConsents={} accessDenials={} hr=0x{:08X} indeterminate={}.",
                              path.filename().native(),
                              permanentConsents,
                              readOnlyConsents,
                              accessDenials,
                              static_cast<unsigned long>(result),
                              summary ? summary->indeterminateItemCount : 0u));
        return done.conditionMet && ! unexpectedDecision && permanentConsents == 1u && readOnlyConsents == 1u && accessDenials == (expectDenial ? 1u : 0u) &&
               result == (expectDenial ? S_FALSE : S_OK) && summary && summary->indeterminateItemCount == 0u && summary->unknownSourceCount == 0u &&
               GetForegroundWindow() == foreground;
    };

    const bool denialReportedAfterConsent = runExactReadOnlyDelete(deleteReadOnly, true);
    const auto afterTask                  = proveFile(deleteReadOnly);
    const bool retainedExactly            = hasBytes(afterTask, readOnlyText) && sameId(originalReadOnly->id, afterTask->id) &&
                                            afterTask->basic.FileAttributes == originalReadOnly->basic.FileAttributes &&
                                            afterTask->basic.LastWriteTime.QuadPart == originalReadOnly->basic.LastWriteTime.QuadPart;
    AppendLog(std::format(L"I71 exact read-only Delete ACL: denied original retained exactly={}.", retainedExactly));
    if (! denialReportedAfterConsent || ! retainedExactly || ! restoreDacls())
        return reject(L"exact Permanent Delete did not report Access denied and retain the original after read-only consent");

    const HRESULT confirmedHr = state.fsLocal->DeleteItem(deleteReadOnly.c_str(), readonlyGrant);
    if (confirmedHr != S_OK || ! absent(deleteReadOnly))
        return reject(L"explicit read-only deletion failed after restoring attribute-write access");
    AppendLog(L"I71 native Permanent Delete ACL: both ordinary files removed, denied read-only file retained, and the authorized control removed after "
              L"restoring access.");
    const auto authorizedReadOnly = deleteRoot / L"readonly-authorized.bin";
    if (! SelfTest::WriteTextFile(authorizedReadOnly, readOnlyText) ||
        ! SetFileAttributesW(authorizedReadOnly.c_str(), FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_ARCHIVE) ||
        ! runExactReadOnlyDelete(authorizedReadOnly, false) || ! absent(authorizedReadOnly))
        return reject(L"exact Permanent Delete did not remove the read-only file after consent with attribute-write access");
    passed = true;
    return true;
}
