#include "Commands.Tests.Runner.h"

#ifdef ENABLE_TESTS

#include <DxUi/NativeMenuInterop.h>

#include "Common.Tests.PerfJsonl.h"
#include "Framework.h"
#include "NaturalSort.h"
#include "Version.h"

#include <UIAutomation.h>
#include <psapi.h>
#if defined(__SANITIZE_ADDRESS__)
#include <sanitizer/allocator_interface.h>
#endif
#include <shellapi.h>
#include <shlobj.h>
#include <shobjidl.h>
#include <wincodec.h>
#include <winioctl.h>

#include <algorithm>
#include <array>
#include <atomic>
#include <chrono>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <cwctype>
#include <filesystem>
#include <format>
#include <fstream>
#include <initializer_list>
#include <iterator>
#include <limits>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <system_error>
#include <thread>
#include <tuple>
#include <unordered_set>
#include <vector>

#pragma warning(push)
// WIL headers: deleted copy/move and unused inline Helpers
#pragma warning(disable : 4625 4626 5026 5027 4514 28182)
#include <wil/filesystem.h>
#include <wil/resource.h>
namespace CommandsSelfTestWilWarningSilence
{
struct ForceWilTemplateInstantiations
{
    wil::unique_hfile file;
    wil::unique_hlocal_ptr<wchar_t*> argv;
    wil::unique_hglobal global;
    wil::unique_cotaskmem_ptr<DVTARGETDEVICE> clipboardTargetDevice;
};
} // namespace CommandsSelfTestWilWarningSilence
#pragma warning(pop)

#pragma warning(push)
#pragma warning(disable : 6297 28182) // yyjson warnings
#include <yyjson.h>
#pragma warning(pop)

#pragma warning(push)
// Project headers pull in DxUi/WIL owning-handle members whose deleted copy operators
// are expected and should not surface as C4625/C4626 noise in this selftest TU.
#pragma warning(disable : 4625 4626)
#include "AppTheme.h"
#include "BatchRenameEngine.h"
#include "BatchRenameExecutionEngine.h"
#include "BatchRenameMenus.h"
#include "BatchRenameWindow.h"
#include "Blake3Digest.h"
#include "ChangeCase.h"
#include "CommandDispatch.Debug.h"
#include "CommandPaletteWindow.h"
#include "CommandRegistry.h"
#include "CommandRuntimeState.h"
#include "CommandVisuals.h"
#include "Common.Tests.SandboxPath.h"
#include "Common.Tests.WindowActivationGuard.h"
#include "CompareDirectoriesWindow.h"
#include "ConnectionCredentialPromptDialog.h"
#include "ConnectionManagerWindow.h"
#include "ConnectionSecrets.h"
#include "ContentDigest.h"
#include "DirectoryInfoCache.h"
#include "DxUiThemePalette.h"
#include "FileActionLauncher.h"
#include "FileActionResolver.h"
#include "FileOperationArtifactRegistry.h"
#include "FileOperationConfirmation.h"
#include "FileOperationDurableStore.h"
#include "FileOperationMoveBreadcrumb.h"
#include "FileSystemPluginManager.h"
#include "FileSystemRouteContract.h"
#include "FileSystemRouteProviderBase.h"
#include "FindFilesWindow.h"
#include "FloatingTerminalWindow.h"
#include "FluentIcons.h"
#include "FolderViewEmptyStateLayout.h"
#include "FolderWindow.FileOperations.IssuesPane.h"
#include "FolderWindow.FileOperations.Popup.h"
#include "FolderWindow.FileOperations.State.Private.h"
#include "FolderWindow.FileOperationsInternal.h"
#include "FolderWindow.FileSystem.Private.h"
#include "FolderWindow.h"
#include "HandleIo.h"
#include "Helpers.h"
#include "HostServices.h"
#include "IconCache.h"
#include "LocalFileTransaction.h"
#include "LocalSearchIndexCore.h"
#include "ManagePluginsDialog.h"
#include "NavigationLocation.h"
#include "NavigationView.h"
#include "PlugInterfaces/Factory.h"
#include "Preferences.Internal.h"
#include "Preferences.h"
#include "ProcessCommandLine.h"
#include "RedSalamander.h"
#include "SearchServiceBroker.h"
#include "SelfTest/Common/Common.Tests.LatencyHooks.h"
#include "SessionState.h"
#include "SettingsHotReload.h"
#include "SettingsSave.h"
#include "ShortcutCommandCatalog.h"
#include "ShortcutDefaults.h"
#include "ShortcutManager.h"
#include "ShortcutText.h"
#include "ShortcutsWindow.h"
#include "SplashScreen.h"
#include "StringConversion.h"
#include "TerminalHostSupport.h"
#include "TestSupport/TestSupport.Tests.ChildProcess.h"
#include "TestSupport/TestSupport.Tests.DesktopObservation.h"
#include "TestSupport/TestSupport.Tests.DirectedSelfTestInputWarning.h"
#include "TestSupport/TestSupport.Tests.Runner.h"
#include "TestSupport/TestSupport.Tests.WindowScreenshot.h"
#include "ThroughputParsing.h"
#include "Ui/AlertOverlayWindow.h"
#include "ViewerDxUiTheme.h"
#include "ViewerPluginManager.h"
#include "WindowBackdropPolicy.h"
#include "WindowMessages.h"
#include "WindowPlacementPersistence.h"
#include "WindowSizing.h"
#include "WindowsHello.h"
#include "resource.h"
#include <DxUi/Diagnostics.h>
#include <DxUi/FrameRuntime.h>
#include <DxUi/Typography.h>
#pragma warning(pop)

// Resolve lazily after wWinMain constructs the application FolderWindow (and after DxUiFailureHost::Start).
#define g_folderWindow (GetApplicationFolderWindowForSelfTest())
static Common::Settings::Settings& g_settings = GetApplicationSettingsForSelfTest();

namespace
{
constexpr std::wstring_view kViewerSpaceHoverCacheCase = L"cmd_viewer_space_hover_does_not_rebuild_static_cache";
constexpr std::array<std::wstring_view, 14> kCommandsSelfTestFamilies{{
    L"settings",
    L"theme-overlay",
    L"batch-rename",
    L"plugin-config",
    L"connections",
    L"preferences",
    L"search",
    L"shell-commands",
    L"shortcuts",
    L"compare-options",
    L"file-operations",
    L"navigation",
    L"dialogs",
    L"view-commands",
}};

constexpr PrefCategory kPrefCategoryGeneral            = static_cast<PrefCategory>(0);
constexpr PrefCategory kPrefCategoryPanes              = static_cast<PrefCategory>(1);
constexpr PrefCategory kPrefCategoryViewers            = static_cast<PrefCategory>(2);
constexpr PrefCategory kPrefCategoryEditors            = static_cast<PrefCategory>(3);
constexpr PrefCategory kPrefCategoryKeyboard           = static_cast<PrefCategory>(4);
constexpr PrefCategory kPrefCategoryMouse              = static_cast<PrefCategory>(5);
constexpr PrefCategory kPrefCategoryThemes             = static_cast<PrefCategory>(6);
constexpr PrefCategory kPrefCategoryPlugins            = static_cast<PrefCategory>(7);
constexpr PrefCategory kPrefCategoryFileOperations     = static_cast<PrefCategory>(11);
constexpr PrefCategory kPrefCategoryUserMenu           = static_cast<PrefCategory>(12);
constexpr PrefCategory kPrefCategoryCompareDirectories = static_cast<PrefCategory>(9);
constexpr PrefCategory kPrefCategoryHotPaths           = static_cast<PrefCategory>(10);
constexpr PrefCategory kPrefCategoryAdvanced           = static_cast<PrefCategory>(8);

[[nodiscard]] constexpr int PreferencesRootRowForCategory(const PrefCategory category) noexcept
{
    if (category == kPrefCategoryGeneral)
        return 0;
    if (category == kPrefCategoryPanes)
        return 1;
    if (category == kPrefCategoryViewers)
        return 2;
    if (category == kPrefCategoryEditors)
        return 3;
    if (category == kPrefCategoryUserMenu)
        return 4;
    if (category == kPrefCategoryKeyboard)
        return 5;
    if (category == kPrefCategoryMouse)
        return 6;
    if (category == kPrefCategoryThemes)
        return 7;
    if (category == kPrefCategoryPlugins)
        return 8;
    if (category == kPrefCategoryFileOperations)
        return 9;
    if (category == PrefCategory::Confirmation)
        return 10;
    if (category == kPrefCategoryCompareDirectories)
        return 11;
    if (category == kPrefCategoryHotPaths)
        return 12;
    if (category == kPrefCategoryAdvanced)
        return 13;
    return -1;
}

void Trace(std::wstring_view message) noexcept
{
    SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::Commands, message);
    SelfTest::AppendSelfTestTrace(message);
}

void PumpPendingMessages() noexcept
{
    constexpr size_t kMaxMessagesPerPump = 512u;
    const auto deadline                  = std::chrono::steady_clock::now() + std::chrono::milliseconds(10);

    // Commands waits must revisit their deadline and ownership predicates even
    // while paints replenish the queue. Reuse the canonical dispatch primitive;
    // one already-started window procedure is not preemptible by this budget.
    for (size_t messageCount = 0u; messageCount < kMaxMessagesPerPump; ++messageCount)
    {
        if (RedSalamander::TestSupport::PumpPendingMessages(1u) == 0u || std::chrono::steady_clock::now() >= deadline)
        {
            break;
        }
    }
}

using RedSalamander::TestSupport::DirectedSelfTestInputWarning;

using CaseState = SelfTest::CaseState;

struct SettingsHotReloadTestWindowState
{
    std::atomic<uint32_t> changeCount{0};
    std::atomic<ULONGLONG> lastTickCount{0};
    std::atomic<uint64_t> lastSessionGeneration{0u};

    SettingsHotReloadTestWindowState()                                                   = default;
    SettingsHotReloadTestWindowState(const SettingsHotReloadTestWindowState&)            = delete;
    SettingsHotReloadTestWindowState& operator=(const SettingsHotReloadTestWindowState&) = delete;
    SettingsHotReloadTestWindowState(SettingsHotReloadTestWindowState&&)                 = delete;
    SettingsHotReloadTestWindowState& operator=(SettingsHotReloadTestWindowState&&)      = delete;
};

[[nodiscard]] bool WaitForAtomicAtLeast(const std::atomic<uint32_t>& value, uint32_t expected, std::chrono::milliseconds timeout) noexcept;
[[nodiscard]] std::wstring NewGuidText() noexcept;

LRESULT CALLBACK SettingsHotReloadTestWindowProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept
{
    auto* state = reinterpret_cast<SettingsHotReloadTestWindowState*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));

    switch (message)
    {
        case WM_CREATE:
        {
            auto* create = reinterpret_cast<const CREATESTRUCTW*>(lParam);
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(create ? create->lpCreateParams : nullptr));
            InitPostedPayloadWindow(hwnd);
            return 0;
        }

        case WndMsg::kSettingsFileChanged:
        {
            auto payload = TakeMessagePayload<SettingsHotReload::SettingsFileChangedPayload>(hwnd, message, lParam);
            if (state && payload)
            {
                state->lastTickCount.store(payload->tickCount, std::memory_order_release);
                state->lastSessionGeneration.store(payload->sessionGeneration, std::memory_order_release);
                state->changeCount.fetch_add(1u, std::memory_order_acq_rel);
            }
            return 0;
        }

        case WM_NCDESTROY:
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
            static_cast<void>(DrainPostedPayloadsForWindow(hwnd));
            break;
    }

    return DefWindowProcW(hwnd, message, wParam, lParam);
}

[[nodiscard]] HWND CreateSettingsHotReloadTestWindow(SettingsHotReloadTestWindowState& state) noexcept
{
    constexpr wchar_t kClassName[] = L"RedSalamander.SettingsHotReloadSelfTestWindow";

    HINSTANCE instance = GetModuleHandleW(nullptr);
    WNDCLASSW existing{};
    if (GetClassInfoW(instance, kClassName, &existing) == FALSE)
    {
        WNDCLASSW wc{};
        wc.lpfnWndProc   = SettingsHotReloadTestWindowProc;
        wc.hInstance     = instance;
        wc.lpszClassName = kClassName;
        if (RegisterClassW(&wc) == 0 && GetLastError() != ERROR_CLASS_ALREADY_EXISTS)
        {
            return nullptr;
        }
    }

    return CreateWindowExW(0, kClassName, L"", 0, 0, 0, 0, 0, HWND_MESSAGE, nullptr, instance, &state);
}

void CleanupSettingsArtifacts(std::wstring_view appId) noexcept
{
    if (appId.empty())
    {
        return;
    }

    std::error_code ec;

    const std::filesystem::path settingsPath = Common::Settings::GetSettingsPath(appId);
    const std::filesystem::path schemaPath   = Common::Settings::GetSettingsSchemaPath(appId);

    if (! schemaPath.empty())
    {
        std::filesystem::remove(schemaPath, ec);
        ec.clear();
    }

    if (! settingsPath.empty())
    {
        std::filesystem::remove(settingsPath, ec);
        ec.clear();
        std::filesystem::path lockPath = settingsPath;
        lockPath += L".lock";
        std::filesystem::remove(lockPath, ec);
        ec.clear();

        const std::filesystem::path directory = settingsPath.parent_path();
        const std::wstring backupPrefix       = settingsPath.filename().wstring() + L".bad.";
        if (! directory.empty())
        {
            for (std::filesystem::directory_iterator it(directory, ec), end; ! ec && it != end; it.increment(ec))
            {
                if (! it->is_regular_file(ec))
                {
                    ec.clear();
                    continue;
                }

                const std::wstring candidate = it->path().filename().wstring();
                if (OrdinalString::StartsWithNoCase(candidate, backupPrefix))
                {
                    std::filesystem::remove(it->path(), ec);
                    ec.clear();
                }
            }
        }
    }
}

[[nodiscard]] std::filesystem::path FindSettingsBackupArtifact(std::wstring_view appId) noexcept
{
    if (appId.empty())
    {
        return {};
    }

    std::error_code ec;
    const std::filesystem::path settingsPath = Common::Settings::GetSettingsPath(appId);
    if (settingsPath.empty())
    {
        return {};
    }

    const std::filesystem::path directory = settingsPath.parent_path();
    const std::wstring backupPrefix       = settingsPath.filename().wstring() + L".bad.";
    if (directory.empty())
    {
        return {};
    }

    for (std::filesystem::directory_iterator it(directory, ec), end; ! ec && it != end; it.increment(ec))
    {
        if (! it->is_regular_file(ec))
        {
            ec.clear();
            continue;
        }

        const std::wstring candidate = it->path().filename().wstring();
        if (OrdinalString::StartsWithNoCase(candidate, backupPrefix))
        {
            return it->path();
        }
    }

    return {};
}

void RestoreMainSettingsHotReload(HWND mainWindow, CaseState& state) noexcept
{
    if (! mainWindow || ! IsWindow(mainWindow))
    {
        return;
    }

    const HRESULT hr = SettingsHotReload::Start(mainWindow, L"RedSalamander");
    state.Require(SUCCEEDED(hr), L"Failed to restore main settings hot-reload watcher.");
}

// ── Shared cross-family helpers ──────────────────────────────────────────────
// Structs and forward declarations used by more than one included self-test family source file.

struct EnumerateStopAfterFirstState final
{
    uint32_t seenCandidates = 0u;
};

HRESULT STDMETHODCALLTYPE StopAfterFirstIndexedCandidate(LocalSearchIndexCore::Candidate* candidate, void* cookie) noexcept
{
    if (candidate == nullptr || cookie == nullptr)
    {
        return E_POINTER;
    }

    auto& state = *static_cast<EnumerateStopAfterFirstState*>(cookie);
    ++state.seenCandidates;
    return S_FALSE;
}

struct ChangeCasePromptAutomationState final
{
    std::atomic<bool> sawDialog{false};
    std::atomic<bool> includeEnabled{false};
    std::atomic<bool> closed{false};

    ChangeCasePromptAutomationState()                                                  = default;
    ChangeCasePromptAutomationState(const ChangeCasePromptAutomationState&)            = delete;
    ChangeCasePromptAutomationState& operator=(const ChangeCasePromptAutomationState&) = delete;
    ChangeCasePromptAutomationState(ChangeCasePromptAutomationState&&)                 = delete;
    ChangeCasePromptAutomationState& operator=(ChangeCasePromptAutomationState&&)      = delete;
};

void AutomateChangeCasePrompt(
    HWND mainWindow, ChangeCasePromptAutomationState& dlgState, size_t styleIndex, size_t targetIndex, bool includeSubdirs, bool accept) noexcept;

struct PaneFilterDialogAutomationState final
{
    std::atomic<bool> sawDialog{false};
    std::atomic<bool> closed{false};

    PaneFilterDialogAutomationState()                                                  = default;
    PaneFilterDialogAutomationState(const PaneFilterDialogAutomationState&)            = delete;
    PaneFilterDialogAutomationState& operator=(const PaneFilterDialogAutomationState&) = delete;
    PaneFilterDialogAutomationState(PaneFilterDialogAutomationState&&)                 = delete;
    PaneFilterDialogAutomationState& operator=(PaneFilterDialogAutomationState&&)      = delete;
};

void AutomatePaneFilterDialog(HWND mainWindow, PaneFilterDialogAutomationState& dlgState, bool enabled, std::wstring_view maskText, bool accept) noexcept;

template <typename WorkerFunc> void RunRenamePromptModalCycle(HWND mainWindow, WorkerFunc&& workerFunc) noexcept;
template <typename WorkerFunc> void RunCreateDirectoryPromptModalCycle(HWND mainWindow, WorkerFunc&& workerFunc) noexcept;
template <typename WorkerFunc> void RunChangeCasePromptModalCycle(HWND mainWindow, WorkerFunc&& workerFunc) noexcept;

[[nodiscard]] AppBackdropType AppBackdropTypeFromWindowBackdropKind(Common::WindowBackdrop::Kind kind) noexcept
{
    switch (kind)
    {
        case Common::WindowBackdrop::Kind::Mica: return AppBackdropType::Mica;
        case Common::WindowBackdrop::Kind::Acrylic: return AppBackdropType::Acrylic;
        case Common::WindowBackdrop::Kind::MicaAlt: return AppBackdropType::MicaAlt;
        case Common::WindowBackdrop::Kind::None:
        default: return AppBackdropType::None;
    }
}

[[nodiscard]] AppTheme MakeWindowBackdropSelfTestTheme(Common::Settings::WindowBackdropMode mode, std::wstring_view seed) noexcept
{
    AppTheme theme              = ResolveAppTheme(ThemeMode::Dark, seed);
    theme.highContrast          = false;
    theme.primaryWindowBackdrop = AppBackdropTypeFromWindowBackdropKind(Common::WindowBackdrop::Resolve(mode, Common::WindowBackdrop::Target::Primary, false));
    theme.toolWindowBackdrop    = AppBackdropTypeFromWindowBackdropKind(Common::WindowBackdrop::Resolve(mode, Common::WindowBackdrop::Target::Tool, false));
    return theme;
}

[[nodiscard]] bool WaitForAppliedBackdropKind(HWND hwnd, Common::WindowBackdrop::Kind expectedKind, std::wstring_view label, CaseState& state) noexcept
{
    using namespace std::chrono_literals;

    if (! hwnd || IsWindow(hwnd) == FALSE)
    {
        state.Require(false, std::format(L"{} window handle invalid for DWM backdrop validation.", label));
        return false;
    }

    const auto deadline = std::chrono::steady_clock::now() + SelfTest::Scale(3000ms);
    while (std::chrono::steady_clock::now() < deadline)
    {
        PumpPendingMessages();
        const std::optional<Common::WindowBackdrop::Kind> actual = Common::WindowBackdrop::TryGetAppliedWindowBackdropKind(hwnd);
        if (actual.has_value() && actual.value() == expectedKind)
        {
            return true;
        }

        std::this_thread::sleep_for(20ms);
    }

    const std::optional<Common::WindowBackdrop::Kind> actual = Common::WindowBackdrop::TryGetAppliedWindowBackdropKind(hwnd);
    state.Require(actual.has_value(), std::format(L"{} should expose an applied DWM backdrop value.", label));
    if (! actual.has_value())
    {
        return false;
    }

    state.Require(
        actual.value() == expectedKind,
        std::format(L"{} should report applied backdrop kind {} but reported {}.", label, static_cast<int>(expectedKind), static_cast<int>(actual.value())));
    return state.failure.empty();
}

// ── Test family includes ─────────────────────────────────────────────────────
// Each included .cpp family file contributes test functions and a RunXxxCases() dispatcher.
// Keep Settings first: it currently owns shared UIA/window helper definitions consumed by
// the other command selftest families.

// clang-format off: included families depend on definitions in the preceding families.
#include "Commands.Tests.Settings.cpp"
#include "Commands.Tests.ThemeOverlay.cpp"
#include "Commands.Tests.BatchRename.cpp"
#include "Commands.Tests.CompareOptions.cpp"
#include "Commands.Tests.Connections.cpp"
#include "Commands.Tests.Dialogs.cpp"
#include "Commands.Tests.FileOps.cpp"
#include "Commands.Tests.PluginConfig.cpp"
#include "Commands.Tests.Preferences.cpp"
#include "Commands.Tests.Navigation.cpp"
#include "Commands.Tests.Search.cpp"
#include "Commands.Tests.ShellCommands.cpp"
#include "Commands.Tests.Shortcuts.cpp"
#include "Commands.Tests.ViewCommands.cpp"
// clang-format on

} // namespace

bool CommandsSelfTest::IsKnownFamily(const std::wstring_view family) noexcept
{
    return std::ranges::any_of(kCommandsSelfTestFamilies,
                               [family](const std::wstring_view candidate) noexcept { return SelfTest::SelfTestCaseNameEquals(candidate, family); });
}

bool CommandsSelfTest::CanRunWithoutActivation(const std::wstring_view name) noexcept
{
    return name == L"cmd_directory_cache_invalidation_during_enumeration_is_retained" || name == L"folderView_drop_integrity_guards" ||
           name == L"cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation" || name == L"cmd_guarded_output_and_unpack_policy_contracts" ||
           name == L"cmd_pane_batchRename_admission_worker_owned_cancellable" || name == L"cmd_pane_changeCase_task_payload_truth" ||
           name == L"main_menu_information_architecture" || (name == kSettingsSaveQueueCase && GetSettingsSaveChildMode() != SettingsSaveChildMode::None);
}

std::vector<std::wstring> CommandsSelfTest::ListCases(const SelfTest::SelfTestOptions& options) noexcept
{
    SelfTest::SelfTestOptions listOptions = options;
    listOptions.failFast                  = false;
    listOptions.writeJsonSummary          = false;
    listOptions.listCasesOnly             = true;

    SelfTest::SelfTestSuiteResult suite{};
    static_cast<void>(Run(nullptr, listOptions, &suite));

    std::vector<std::wstring> names;
    names.reserve(suite.cases.size());
    for (const SelfTest::SelfTestCaseResult& result : suite.cases)
    {
        names.push_back(result.name);
    }
    return names;
}

bool CommandsSelfTest::Run(HWND mainWindow, const SelfTest::SelfTestOptions& options, SelfTest::SelfTestSuiteResult* outResult) noexcept
{
    SelfTest::AppendSelfTestTrace(L"CommandsSelfTest::Run: entry");
    const auto startedAt = std::chrono::steady_clock::now();

    SelfTest::SelfTestSuiteResult suite{};
    suite.suite = SelfTest::SelfTestSuite::Commands;

    Trace(L"CommandsSelfTest: begin");

    const bool autoPromptsBefore = HostGetAutoAcceptPrompts();
    HostSetAutoAcceptPrompts(true);
    const auto restoreAutoPrompts = wil::scope_exit([&] { HostSetAutoAcceptPrompts(autoPromptsBefore); });
    const auto releaseUiaCache    = wil::scope_exit([] { ReleaseThreadUiAutomationForSelfTest(); });

    const auto runRegisteredCases = [&](const SelfTest::SelfTestOptions& runOptions) noexcept
    {
        const auto runFamily = [&](const std::wstring_view family, auto&& callback) noexcept
        {
            if (runOptions.commandsFamily.empty() || SelfTest::SelfTestCaseNameEquals(runOptions.commandsFamily, family))
            {
                callback();
            }
        };
        runFamily(L"settings", [&] { RunSettingsCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"theme-overlay", [&] { RunThemeCycleOverlayCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"batch-rename", [&] { RunBatchRenameCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"plugin-config", [&] { RunPluginConfigCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"connections", [&] { RunConnectionsCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"preferences", [&] { RunPreferencesCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"search", [&] { RunSearchCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"shell-commands", [&] { RunShellCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"shortcuts", [&] { RunShortcutsCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"compare-options", [&] { RunCompareOptionsCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"file-operations", [&] { RunFileOpsCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"navigation", [&] { RunNavigationCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"dialogs", [&] { RunDialogsCommandsSelfTestCases(mainWindow, runOptions, suite); });
        runFamily(L"view-commands", [&] { RunViewCommandsCommandsSelfTestCases(mainWindow, runOptions, suite); });
    };

    // These exact cases have no foreground-input or main-window isolation
    // contract. Broad Commands runs retain the existing warning and isolation.
    const bool noActivationDirectCase = CanRunWithoutActivation(options.caseFilter) && options.flakyProofCaseName.empty() && options.orderProofCaseName.empty();
    if (! options.listCasesOnly && noActivationDirectCase && RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread())
    {
        runRegisteredCases(options);
    }
    else if (! options.listCasesOnly && options.caseFilter == L"cmd_product_documentation_gallery" &&
             RedSalamander::TestSupport::ScopedWindowActivationBlocker::IsActiveForCurrentThread())
    {
        runRegisteredCases(options);
    }
    else if (! options.listCasesOnly)
    {
        bool hostedArm64HoverPinnedFirst                            = false;
        const std::vector<std::wstring> declaredCases               = ListCases(options);
        std::vector<SelfTest::SelfTestCaseExecution> executionOrder = SelfTest::BuildSelfTestCaseExecutionOrder(options, declaredCases);
#if defined(_M_ARM64) && ! defined(_M_ARM64EC)
        using RedSalamander::TestSupport::GetEnvironmentString;
        if (options.caseFilter.empty() && options.commandsFamily.empty() && options.repeatCount == 1u &&
            GetEnvironmentString(L"REDSALAMANDER_HOSTED_TEST_DESKTOP") == L"default" && GetEnvironmentString(L"RS_HOSTED_ARM64_STOCK_PREPARATION") == L"1" &&
            GetEnvironmentString(L"GITHUB_ACTIONS") == L"true" && GetEnvironmentString(L"RUNNER_ENVIRONMENT") == L"github-hosted" &&
            GetEnvironmentString(L"GITHUB_REPOSITORY") == L"RedSalamanders/RedSalamander")
        {
            // Use the freshly prepared desktop for the live pointer witness in both broad orders.
            // Moving it after order generation preserves the chosen order of every remaining case.
            const auto hover = std::ranges::find_if(
                executionOrder, [](const SelfTest::SelfTestCaseExecution& execution) noexcept { return execution.name == kViewerSpaceHoverCacheCase; });
            if (hover != executionOrder.end())
            {
                std::rotate(executionOrder.begin(), hover, std::next(hover));
                hostedArm64HoverPinnedFirst = true;
                SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::Commands, L"Hosted ARM64 Commands starts with the live ViewerSpace hover case.");
            }
        }
#endif
        const std::wstring_view orderMode =
            hostedArm64HoverPinnedFirst
                ? (options.shuffleSeed.has_value() ? std::wstring_view(L"deliberately-ordered-hosted-arm64-pinned-first-over-seeded-shuffle")
                                                   : std::wstring_view(L"deliberately-ordered-hosted-arm64-pinned-first"))
                : (options.shuffleSeed.has_value() ? std::wstring_view(L"seeded-shuffle") : std::wstring_view(L"declared"));
        const std::wstring seedText = options.shuffleSeed.has_value() ? std::format(L"{}", options.shuffleSeed.value()) : std::wstring(L"none");
        Trace(std::format(L"CommandsSelfTest: isolated execution order count={} repeat={} orderMode={} pinnedFirstCase={} shuffleSeed={}",
                          executionOrder.size(),
                          options.repeatCount,
                          orderMode,
                          hostedArm64HoverPinnedFirst ? kViewerSpaceHoverCacheCase : std::wstring_view(L"none"),
                          seedText));
        const DirectedSelfTestInputWarning inputWarning(mainWindow);
        // Attribute broad-order manager drift to its first case boundary. A
        // targeted retry must not silently refresh away missing plugin state.
        std::wstring previousPluginInventory;
        const auto tracePluginInventory = [&](std::wstring_view caseName, std::wstring_view phase) noexcept
        {
            const auto* s3               = FindFileSystemPluginById(L"builtin/file-system-s3");
            const std::wstring inventory = std::format(L"count={} s3Present={} s3Loadable={} s3Disabled={} s3Deferred={} s3Path='{}' s3Error='{}'",
                                                       FileSystemPluginManager::GetInstance().GetPlugins().size(),
                                                       s3 != nullptr,
                                                       s3 && s3->loadable,
                                                       s3 && s3->disabled,
                                                       s3 && s3->unloadDeferred,
                                                       s3 ? s3->path.native() : std::wstring{},
                                                       s3 ? s3->loadError : std::wstring{});
            if (inventory != previousPluginInventory)
            {
                Trace(std::format(L"CommandsPluginInventory: case={} phase={} {}", caseName, phase, inventory));
                previousPluginInventory = inventory;
            }
        };
        size_t executionOrderIndex = 0u;
        for (const SelfTest::SelfTestCaseExecution& execution : executionOrder)
        {
            const size_t orderIndex = executionOrderIndex++;
            Trace(std::format(L"CommandsSelfTest: admit orderIndex={} case={} repeatIndex={} orderMode={} shuffleSeed={}",
                              orderIndex,
                              execution.name,
                              execution.repeatIndex,
                              orderMode,
                              seedText));
            SelfTest::SelfTestOptions caseOptions     = options;
            caseOptions.caseFilter                    = execution.name;
            caseOptions.repeatCount                   = 1u;
            caseOptions.repeatIndex                   = execution.repeatIndex;
            caseOptions.classifierProofSuiteContext   = true;
            caseOptions.classifierProofShuffleContext = options.shuffleSeed.has_value();

            if (caseOptions.failFast && suite.failed != 0)
            {
                runRegisteredCases(caseOptions);
                continue;
            }

            CaseState isolationState{};
            const std::wstring isolationContext = std::format(L"Commands case '{}'", execution.name);
            tracePluginInventory(execution.name, L"before isolation");
            isolationState.Require(inputWarning.IsVisible(), L"The foreground-input warning is unavailable.");
            if (! isolationState.failure.empty() || ! PrepareMainWindowForIsolatedUiCase(mainWindow, isolationState, isolationContext))
            {
                const std::wstring failure = isolationState.failure.empty() ? std::format(L"Failed to isolate the main window before {}.", isolationContext)
                                                                            : std::move(isolationState.failure);
                SelfTest::RunCase(caseOptions,
                                  suite,
                                  execution.name,
                                  [&](CaseState& state) noexcept
                {
                    state.Require(false, failure);
                    return false;
                });
                continue;
            }
            tracePluginInventory(execution.name, L"before case");
            runRegisteredCases(caseOptions);
            tracePluginInventory(execution.name, L"after case");
        }

        // A Recycle the last case left finishing journals its items after that case's boundary
        // purge: let the main window's file operations drain, then purge them before the suite ends.
        if (auto* const fileOps = g_folderWindow.DebugGetFileOperationState(false); fileOps != nullptr)
        {
            using namespace std::chrono_literals;
            const auto drainDeadline = std::chrono::steady_clock::now() + SelfTest::Scale(30'000ms);
            while (fileOps->HasActiveOperations() && std::chrono::steady_clock::now() < drainDeadline)
            {
                PumpPendingMessages();
                std::this_thread::sleep_for(20ms);
            }
            if (fileOps->HasActiveOperations())
            {
                Trace(L"CommandsSelfTest: file operations were still active at the suite-end Recycle Bin purge");
            }
        }
        SelfTest::PurgeRecycledTestItemsAtSuiteEnd(suite);
    }
    else
    {
        runRegisteredCases(options);
    }

    const auto endedAt = std::chrono::steady_clock::now();
    suite.durationMs   = static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::milliseconds>(endedAt - startedAt).count());

    if (outResult)
    {
        *outResult = suite;
    }

    if (options.writeJsonSummary)
    {
        const std::filesystem::path jsonPath = SelfTest::GetSuiteArtifactPath(SelfTest::SelfTestSuite::Commands, L"results.json");
        SelfTest::WriteSuiteJson(suite, jsonPath);
    }

    if (suite.failed != 0)
    {
        Trace(L"CommandsSelfTest: FAIL");
        return false;
    }

    Trace(L"CommandsSelfTest: PASS");
    return true;
}

#endif // ENABLE_TESTS
