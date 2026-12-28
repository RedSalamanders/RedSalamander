#include "WindowActivation.h"
#include <algorithm>
#include <array>
#include <atomic>
#include <cerrno>
#include <chrono>
#include <cmath>
#include <cstddef>
#include <cstdlib>
#include <cstring>
#include <cwchar>
#include <cwctype>
#include <filesystem>
#include <format>
#include <limits>
#include <memory>
#include <mutex>
#include <optional>
#include <span>
#include <string>
#include <system_error>
#include <unordered_map>
#include <vector>

#include "AppTheme.h"
#include "FluentIcons.h"
#include "LocalizationManager.h"
#include "MaskSyntax.h"
#include "MinimumOsVersion.h"
#include "NavigationLocation.h"
#include "SettingsStore.h"
#include "resource.h"
#include <DxUi/FocusRestore.h>

#pragma warning(push)
// WIL: C4625 (copy ctor deleted), C4626 (copy assign deleted), C5026 (move ctor deleted), C5027 (move assign deleted)
#pragma warning(disable : 4625 4626 5026 5027 28182)
#include <wil/resource.h>
#include <wil/win32_helpers.h>
#pragma warning(pop)

#include <shellapi.h>
#include <shlobj_core.h>
#include <strsafe.h>
#include <winnetwk.h>
#include <wtsapi32.h>

#pragma comment(lib, "Mpr.lib")
#pragma comment(lib, "Wtsapi32.lib")

// Define the ETW provider for RedSalamander.exe
// Each executable must have its own provider instance with the same GUID
#define REDSAL_DEFINE_TRACE_PROVIDER
#include "Helpers.h"
#include "PathUtils.h"

#include "ExceptionHelpers.h"
#include "Version.h"

#include "BatchRenameWindow.h"
#include "CommandPaletteWindow.h"
#include "CommandRegistry.h"
#include "CommandRuntimeState.h"
#include "CompareDirectoriesWindow.h"
#include "ConnectionCredentialPromptDialog.h"
#include "ConnectionManagerWindow.h"
#include "CrashHandler.h"
#include "CrashQuarantine.h"
#include "DirectoryInfoCache.h"
#include "DxUiFailureHost.h"
#include "DxUiThemePalette.h"
#include "FileActionLauncher.h"
#include "FileActionResolver.h"
#include "FileSystemPluginManager.h"
#include "FindFilesWindow.h"
#include "FloatingTerminalWindow.h"
#include "FolderWindow.h"
#include "Framework.h"
#include "HostServices.h"
#include "IconCache.h"
#include "ManagePluginsDialog.h"
#include "ModalWindowShell.h"
#include "Preferences.h"
#include "RedSalamander.h"
#include "SessionState.h"
#include "SettingsFileLauncher.h"
#include "SettingsHotReload.h"
#include "SettingsSave.h"
#include "SettingsSchemaExport.h"
#include "ShortcutDefaults.h"
#include "ShortcutManager.h"
#include "ShortcutsWindow.h"
#include "SplashScreen.h"
#include "StartupMetrics.h"
#include "TestSupport/TestSupport.Tests.Runner.h"
#include "Ui/AnimationDispatcher.h"
#include "Ui/ThemeCycleOverlayWindow.h"
#include "ViewerPluginManager.h"
#include "WindowMessages.h"
#include "WindowPlacementPersistence.h"
#include "WindowSizing.h"
#include <DxUi/DxUi.h>

#ifdef ENABLE_TESTS
#include "CommandDispatch.Debug.h"
#include "CommandDispatch.h"
#include "Commands.Tests.Runner.h"
#include "Common.Tests.WindowActivationGuard.h"
#include "CompareDirectoriesEngine.Tests.Runner.h"
#include "FolderWindow.FileOperations.Tests.OwnedShutdown.h"
#include "FolderWindow.FileOperations.Tests.Runner.h"
#include "TestSupport/TestSupport.Tests.DirectedSelfTestInputWarning.h"
#include "TestSupport/TestSupport.Tests.FailureReports.h"
#endif

PCWSTR REDSALAMANDER_TEXT_VERSION = L"RedSalamander " VERSINFO_VERSION;

constexpr int MAX_LOADSTRING = 100;

namespace
{
struct ApplicationContext final
{
    ApplicationContext()                                     = default;
    ApplicationContext(const ApplicationContext&)            = delete;
    ApplicationContext& operator=(const ApplicationContext&) = delete;
    ApplicationContext(ApplicationContext&&)                 = delete;
    ApplicationContext& operator=(ApplicationContext&&)      = delete;

    HINSTANCE instance = nullptr;
    std::atomic<HWND> folderWindowHandle{nullptr};
    ThemeMode themeMode = ThemeMode::System;
    Common::Settings::Settings settings;
};

ApplicationContext g_applicationContext;
FolderWindow* g_folderWindowPtr                                    = nullptr;
RedSalamander::Ui::ThemeCycleOverlayWindow* g_themeCycleOverlayPtr = nullptr;

// Keep the staged migration readable inside this composition-root translation unit. These
// aliases have internal linkage; production consumers receive explicit narrow dependencies.
HINSTANCE& g_hInstance                 = g_applicationContext.instance;
std::atomic<HWND>& g_hFolderWindow     = g_applicationContext.folderWindowHandle;
ThemeMode& g_themeMode                 = g_applicationContext.themeMode;
Common::Settings::Settings& g_settings = g_applicationContext.settings;

[[nodiscard]] FolderWindow& GetFolderWindow() noexcept
{
    return *g_folderWindowPtr;
}

[[nodiscard]] RedSalamander::Ui::ThemeCycleOverlayWindow& GetThemeCycleOverlay() noexcept
{
    return *g_themeCycleOverlayPtr;
}
} // namespace

#ifdef ENABLE_TESTS
FolderWindow& GetApplicationFolderWindowForSelfTest() noexcept
{
    return *g_folderWindowPtr;
}

Common::Settings::Settings& GetApplicationSettingsForSelfTest() noexcept
{
    return g_applicationContext.settings;
}
#endif

void ApplyThemeId(HWND hWnd, std::wstring_view themeId, bool preserveThemeCycleOverlay = false);
void SelectThemeTarget(HWND hWnd, std::wstring_view themeId, RedSalamander::Ui::CommandInvocationSource source);
void SelectAdjacentTheme(HWND hWnd, int direction, RedSalamander::Ui::CommandInvocationSource source);
[[nodiscard]] std::vector<RedSalamander::Ui::ThemeCycleOverlayTheme> BuildThemeCycleRing();

namespace
{
constexpr wchar_t kAppId[]                           = L"RedSalamander";
constexpr wchar_t kMainWindowId[]                    = L"MainWindow";
constexpr wchar_t kPreferencesWindowId[]             = L"PreferencesWindow";
constexpr wchar_t kConnectionManagerWindowId[]       = L"ConnectionManagerWindow";
constexpr wchar_t kShortcutsWindowId[]               = L"ShortcutsWindow";
constexpr wchar_t kFindFilesWindowId[]               = L"FindFilesWindow";
constexpr wchar_t kItemPropertiesWindowId[]          = L"ItemPropertiesWindow";
constexpr wchar_t kItemPropertiesWindowClassName[]   = L"RedSalamander.ItemPropertiesWindow";
constexpr wchar_t kAboutDialogWindowClassName[]      = L"RedSalamander.AboutWindow";
constexpr wchar_t kFatalErrorDialogWindowClassName[] = L"RedSalamander.FatalErrorWindow";
constexpr wchar_t kExternalHelpUrl[]                 = L"https://github.com/RedSalamanders/RedSalamander/tree/main/docs#readme";
constexpr wchar_t kLeftPaneSlot[]                    = L"left";
constexpr wchar_t kRightPaneSlot[]                   = L"right";

enum class RuntimeSettingsSaveOwner : uint8_t
{
    None,
    SessionEnd,
    NormalShutdown,
};

std::atomic<RuntimeSettingsSaveOwner> g_runtimeSettingsSaveOwner{RuntimeSettingsSaveOwner::None};
std::atomic_bool g_mainWindowCloseCommitted{false};
#ifdef ENABLE_TESTS
constexpr UINT kFatalErrorDialogDebugGetSnapshotMessage   = WM_APP + 0x71;
constexpr UINT kFatalErrorDialogDebugScrollByWheelMessage = WM_APP + 0x72;
constexpr double kSelfTestTimeoutMultiplierDefault        = 1.0;
constexpr double kSelfTestTimeoutMultiplierMin            = 0.1;
constexpr double kSelfTestTimeoutMultiplierMax            = 100.0;
constexpr uint32_t kSelfTestRepeatDefault                 = 1u;
constexpr uint32_t kSelfTestRepeatMax                     = 100u;
std::mutex g_debugConnectionManagerConnectMutex;
bool g_debugConnectionManagerConnectSeen    = false;
uint8_t g_debugConnectionManagerConnectPane = 0u;
std::wstring g_debugConnectionManagerConnectName;
bool g_debugConnectionManagerConnectSuppressNavigation = false;
std::mutex g_debugRereadAssociationsMutex;
const Common::Settings::Settings* g_debugRereadAssociationsSettingsOverride = nullptr;
RereadAssociationsDebugSnapshot g_debugRereadAssociationsSnapshot{};
bool g_debugRereadAssociationsSnapshotValid = false;
std::mutex g_debugSessionEndSettingsMutex;
SessionEndSettingsWriterForSelfTest g_debugSessionEndSettingsWriter = nullptr;
SessionEndSettingsDebugSnapshot g_debugSessionEndSettingsSnapshot{};
#endif

[[nodiscard]] HWND NormalizeOwnedWindow(HWND ownerWindow) noexcept
{
    return (ownerWindow && IsWindow(ownerWindow) != FALSE) ? ownerWindow : nullptr;
}
AppTheme ResolveConfiguredTheme() noexcept;
bool IsConfiguredThemeResolvable(const Common::Settings::Settings& settings) noexcept;

[[nodiscard]] const wchar_t* TraceApplicationLoopMessageName(UINT message) noexcept
{
    switch (message)
    {
        case WM_NCHITTEST: return L"WM_NCHITTEST";
        case WM_MOUSEACTIVATE: return L"WM_MOUSEACTIVATE";
        case WM_SETCURSOR: return L"WM_SETCURSOR";
        case WM_MOUSEMOVE: return L"WM_MOUSEMOVE";
        case WM_MOUSELEAVE: return L"WM_MOUSELEAVE";
        case WM_LBUTTONDOWN: return L"WM_LBUTTONDOWN";
        case WM_LBUTTONUP: return L"WM_LBUTTONUP";
        case WM_LBUTTONDBLCLK: return L"WM_LBUTTONDBLCLK";
        case WM_RBUTTONDOWN: return L"WM_RBUTTONDOWN";
        case WM_RBUTTONUP: return L"WM_RBUTTONUP";
        case WM_CAPTURECHANGED: return L"WM_CAPTURECHANGED";
        case WM_CANCELMODE: return L"WM_CANCELMODE";
        case WM_SETFOCUS: return L"WM_SETFOCUS";
        case WM_KILLFOCUS: return L"WM_KILLFOCUS";
        case WM_KEYDOWN: return L"WM_KEYDOWN";
        case WM_KEYUP: return L"WM_KEYUP";
        case WM_SYSKEYDOWN: return L"WM_SYSKEYDOWN";
        case WM_SYSKEYUP: return L"WM_SYSKEYUP";
        default: return L"message";
    }
}

[[nodiscard]] bool ShouldTraceFindFilesApplicationLoopMessage(UINT message) noexcept
{
    return (message >= WM_MOUSEFIRST && message <= WM_MOUSELAST) || (message >= WM_NCMOUSEMOVE && message <= WM_NCXBUTTONDBLCLK) ||
           (message >= WM_KEYFIRST && message <= WM_KEYLAST) || message == WM_MOUSEACTIVATE || message == WM_SETCURSOR || message == WM_NCHITTEST ||
           message == WM_CAPTURECHANGED || message == WM_CANCELMODE || message == WM_SETFOCUS || message == WM_KILLFOCUS;
}

void TraceFindFilesApplicationLoopMessage(const MSG& msg, HWND root, std::wstring_view phase) noexcept
{
    if (! DxUi::IsContextMenuDiagnosticsEnabled() || ! ShouldTraceFindFilesApplicationLoopMessage(msg.message))
    {
        return;
    }

    if (! IsFindFilesWindowHandle(root))
    {
        return;
    }
    const HWND findRoot = root;

    POINT cursorScreen{};
    const bool haveCursor     = GetCursorPos(&cursorScreen) != FALSE; // getcursorpos-allow: diagnostic-only
    POINT rootClient          = cursorScreen;
    const bool haveRootClient = haveCursor && ScreenToClient(findRoot, &rootClient) != FALSE;
    HWND childAtCursor        = nullptr;
    if (haveRootClient)
    {
        childAtCursor = ChildWindowFromPointEx(findRoot, rootClient, CWP_SKIPINVISIBLE);
    }

    try
    {
        DxUi::TraceContextMenuDiagnostics(L"app.message-loop.find",
                                          std::format(L"phase={} hwnd={:#x} root={:#x} msg={} msgId={:#x} wParam={:#x} lParam={:#x} "
                                                      L"cursorScreen=({}, {}) haveCursor={} rootClient=({}, {}) haveRootClient={} "
                                                      L"windowAtCursor={:#x} childAtCursor={:#x} focus={:#x} active={:#x} foreground={:#x} capture={:#x}",
                                                      phase,
                                                      reinterpret_cast<uintptr_t>(msg.hwnd),
                                                      reinterpret_cast<uintptr_t>(root),
                                                      TraceApplicationLoopMessageName(msg.message),
                                                      static_cast<unsigned int>(msg.message),
                                                      static_cast<uintptr_t>(msg.wParam),
                                                      static_cast<uintptr_t>(msg.lParam),
                                                      cursorScreen.x,
                                                      cursorScreen.y,
                                                      haveCursor ? 1 : 0,
                                                      rootClient.x,
                                                      rootClient.y,
                                                      haveRootClient ? 1 : 0,
                                                      reinterpret_cast<uintptr_t>(haveCursor ? WindowFromPoint(cursorScreen) : nullptr),
                                                      reinterpret_cast<uintptr_t>(childAtCursor),
                                                      reinterpret_cast<uintptr_t>(GetFocus()),
                                                      reinterpret_cast<uintptr_t>(GetActiveWindow()),
                                                      reinterpret_cast<uintptr_t>(GetForegroundWindow()),
                                                      reinterpret_cast<uintptr_t>(GetCapture())));
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::format_error&)
    {
        // Main-loop tracing is diagnostic only; formatting failure must not change input behavior.
        DxUi::TraceContextMenuDiagnostics(L"app.message-loop.find", L"formatting failed");
    }
}

#ifdef ENABLE_TESTS
struct SelfTestTimeoutMultiplierParseResult final
{
    bool valid   = false;
    double value = kSelfTestTimeoutMultiplierDefault;
};

struct SelfTestRepeatCountParseResult final
{
    bool valid     = false;
    uint32_t value = kSelfTestRepeatDefault;
};

struct SelfTestShuffleSeedParseResult final
{
    bool valid     = false;
    uint64_t value = 0u;
};

[[nodiscard]] SelfTestTimeoutMultiplierParseResult ParseSelfTestTimeoutMultiplier(std::wstring_view value) noexcept
{
    std::wstring valueCopy(value);
    wchar_t* end        = nullptr;
    errno               = 0;
    const double parsed = wcstod(valueCopy.c_str(), &end);
    if (valueCopy.empty() || end == valueCopy.c_str() || (end && *end != L'\0') || errno != 0 || ! std::isfinite(parsed))
    {
        Debug::Error(L"Invalid --selftest-timeout-multiplier value '{}'. Expected a finite number in [{}, {}].",
                     valueCopy,
                     kSelfTestTimeoutMultiplierMin,
                     kSelfTestTimeoutMultiplierMax);
        return {};
    }

    const double clamped = std::clamp(parsed, kSelfTestTimeoutMultiplierMin, kSelfTestTimeoutMultiplierMax);
    if (clamped != parsed)
    {
        Debug::Warning(L"Clamped --selftest-timeout-multiplier from {} to {}. Supported range is [{}, {}].",
                       parsed,
                       clamped,
                       kSelfTestTimeoutMultiplierMin,
                       kSelfTestTimeoutMultiplierMax);
    }

    return {.valid = true, .value = clamped};
}

[[nodiscard]] SelfTestRepeatCountParseResult ParseSelfTestRepeatCount(std::wstring_view value) noexcept
{
    std::wstring valueCopy(value);
    wchar_t* end               = nullptr;
    errno                      = 0;
    const unsigned long parsed = wcstoul(valueCopy.c_str(), &end, 10);
    const bool parseFailure    = valueCopy.empty() || end == valueCopy.c_str() || (end && *end != L'\0') || errno != 0;
    const bool rangeFailure    = parsed < static_cast<unsigned long>(kSelfTestRepeatDefault);
    if (parseFailure || rangeFailure)
    {
        Debug::Error(L"Invalid --selftest-repeat value '{}'. Expected an integer in [{}, {}].", valueCopy, kSelfTestRepeatDefault, kSelfTestRepeatMax);
        return {};
    }

    const uint32_t clamped = static_cast<uint32_t>(std::min<unsigned long>(parsed, kSelfTestRepeatMax));
    if (clamped != parsed)
    {
        Debug::Warning(L"Clamped --selftest-repeat from {} to {}. Supported range is [{}, {}].", parsed, clamped, kSelfTestRepeatDefault, kSelfTestRepeatMax);
    }

    return {.valid = true, .value = clamped};
}

[[nodiscard]] SelfTestShuffleSeedParseResult ParseSelfTestShuffleSeed(std::wstring_view value) noexcept
{
    std::wstring valueCopy(value);
    wchar_t* end                    = nullptr;
    errno                           = 0;
    const unsigned long long parsed = wcstoull(valueCopy.c_str(), &end, 0);
    const bool parseFailure         = valueCopy.empty() || end == valueCopy.c_str() || (end && *end != L'\0') || errno != 0;
    if (parseFailure)
    {
        Debug::Error(L"Invalid --selftest-shuffle value '{}'. Expected a deterministic unsigned seed, decimal or 0x-prefixed hex.", valueCopy);
        return {};
    }

    return {.valid = true, .value = static_cast<uint64_t>(parsed)};
}

[[nodiscard]] std::wstring EscapeJsonString(std::wstring_view value)
{
    std::wstring escaped;
    escaped.reserve(value.size() + 2u);
    for (const wchar_t ch : value)
    {
        switch (ch)
        {
            case L'"': escaped.append(L"\\\""); break;
            case L'\\': escaped.append(L"\\\\"); break;
            case L'\b': escaped.append(L"\\b"); break;
            case L'\f': escaped.append(L"\\f"); break;
            case L'\n': escaped.append(L"\\n"); break;
            case L'\r': escaped.append(L"\\r"); break;
            case L'\t': escaped.append(L"\\t"); break;
            default:
                if (ch < 0x20)
                {
                    escaped.append(std::format(L"\\u{:04X}", static_cast<unsigned int>(ch)));
                }
                else
                {
                    escaped.push_back(ch);
                }
                break;
        }
    }
    return escaped;
}

void AppendJsonStringProperty(std::wstring& json, std::wstring_view name, std::wstring_view value)
{
    json.append(L"\"");
    json.append(name);
    json.append(L"\":\"");
    json.append(EscapeJsonString(value));
    json.append(L"\"");
}

void AppendSelfTestCaseListSuiteJson(std::wstring& json, std::wstring_view suiteName, const std::vector<std::wstring>& names)
{
    json.append(L"{");
    AppendJsonStringProperty(json, L"suite", suiteName);
    json.append(std::format(L",\"count\":{},\"cases\":[", names.size()));

    bool first = true;
    for (const std::wstring& name : names)
    {
        if (! first)
        {
            json.append(L",");
        }
        first = false;

        json.append(L"{");
        AppendJsonStringProperty(json, L"name", name);
        json.append(L"}");
    }

    json.append(L"]}");
}

[[nodiscard]] std::wstring BuildSelfTestCaseListJson(const SelfTest::SelfTestOptions& options, bool includeCompare, bool includeCommands, bool includeFileOps)
{
    struct SuiteCases final
    {
        std::wstring_view name;
        std::vector<std::wstring> cases;
    };

    std::vector<SuiteCases> suites;
    suites.reserve(3u);
    if (includeCompare)
    {
        suites.push_back({L"CompareDirectories", CompareDirectoriesSelfTest::ListCases(options)});
    }
    if (includeCommands)
    {
        suites.push_back({L"Commands", CommandsSelfTest::ListCases(options)});
    }
    if (includeFileOps)
    {
        suites.push_back({L"FileOperations", FileOperationsSelfTest::BuildExpectedCaseNames(options)});
    }

    size_t total = 0u;
    for (const SuiteCases& suite : suites)
    {
        total += suite.cases.size();
    }

    std::wstring json;
    json.reserve(8192u + (total * 96u));
    json.append(L"{\"version\":1");
    if (! options.caseFilter.empty())
    {
        json.append(L",");
        AppendJsonStringProperty(json, L"case_filter", options.caseFilter);
    }
    json.append(std::format(L",\"total\":{},\"suites\":[", total));

    bool first = true;
    for (const SuiteCases& suite : suites)
    {
        if (! first)
        {
            json.append(L",");
        }
        first = false;
        AppendSelfTestCaseListSuiteJson(json, suite.name, suite.cases);
    }

    json.append(L"]}\r\n");
    return json;
}

BOOL CALLBACK CountVisibleOwnedDialogChildWindowsProc(HWND hwnd, LPARAM lParam) noexcept
{
    auto* count = reinterpret_cast<size_t*>(lParam);
    if (! count)
    {
        return FALSE;
    }

    if (IsWindowVisible(hwnd) != FALSE)
    {
        ++(*count);
    }

    return TRUE;
}

[[nodiscard]] size_t CountVisibleOwnedDialogChildWindows(HWND hwnd) noexcept
{
    if (! hwnd || IsWindow(hwnd) == FALSE)
    {
        return 0u;
    }

    size_t count = 0u;
    EnumChildWindows(hwnd, CountVisibleOwnedDialogChildWindowsProc, reinterpret_cast<LPARAM>(&count));
    return count;
}

[[nodiscard]] uint32_t PackArgb(const D2D1_COLOR_F& color) noexcept
{
    const auto toByte = [](float value) noexcept -> uint32_t { return static_cast<uint32_t>(std::clamp(std::lround(value * 255.0f), 0l, 255l)); };

    return (toByte(color.a) << 24u) | (toByte(color.r) << 16u) | (toByte(color.g) << 8u) | toByte(color.b);
}
#endif

class AboutDialogWindow final
{
public:
    AboutDialogWindow(const AboutDialogWindow&)            = delete;
    AboutDialogWindow& operator=(const AboutDialogWindow&) = delete;
    AboutDialogWindow(AboutDialogWindow&&)                 = delete;
    AboutDialogWindow& operator=(AboutDialogWindow&&)      = delete;

    AboutDialogWindow(HWND ownerWindow, const AppTheme& theme) noexcept : _ownerWindow(NormalizeOwnedWindow(ownerWindow)), _theme(theme)
    {
    }

    [[nodiscard]] HRESULT ShowModal() noexcept
    {
        if (const HWND existing = FindWindowW(kAboutDialogWindowClassName, nullptr); existing && IsWindow(existing) != FALSE)
        {
            ShowWindow(existing, IsIconic(existing) ? SW_RESTORE : SW_SHOW);
            Common::RequestForegroundWindow(existing);
            return S_FALSE;
        }

        const HRESULT classHr = EnsureWindowClass();
        if (FAILED(classHr))
        {
            return classHr;
        }

        const std::wstring caption = LoadStringResource(nullptr, IDS_ABOUT_WINDOW_CAPTION);
        Common::ModalWindowShell modalShell(_ownerWindow);
        Common::ModalWindowCreateOptions createOptions;
        createOptions.instance        = g_hInstance;
        createOptions.className       = kAboutDialogWindowClassName;
        createOptions.caption         = caption.c_str();
        createOptions.clientWidthDip  = 420;
        createOptions.clientHeightDip = 170;
        createOptions.createParameter = this;

        HWND hwnd{};
        const HRESULT createHr = modalShell.CreateCentered(createOptions, hwnd);
        if (FAILED(createHr))
        {
            return createHr;
        }
        if (! _hWnd)
        {
            _hWnd.reset(hwnd);
        }

        static_cast<void>(_dxHost.PrimeForShow());
        return modalShell.ShowAndRun(_hWnd.get(), _done, _result, L"About");
    }

    static LRESULT CALLBACK WndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept
    {
        if (message == WM_NCCREATE)
        {
            auto* cs   = reinterpret_cast<CREATESTRUCTW*>(lParam);
            auto* self = static_cast<AboutDialogWindow*>(cs ? cs->lpCreateParams : nullptr);
            if (! self)
            {
                return FALSE;
            }

            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
            if (! self->_hWnd)
            {
                self->_hWnd.reset(hwnd);
            }
            return TRUE;
        }

        auto* self = reinterpret_cast<AboutDialogWindow*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
        if (! self)
        {
            return DefWindowProcW(hwnd, message, wParam, lParam);
        }

        bool handled     = false;
        LRESULT dxResult = 0;
        if (message != WM_CREATE)
        {
            dxResult = self->_dxHost.HandleMessage(hwnd, message, wParam, lParam, handled);
        }
        if (handled)
        {
            if (message == WM_NCDESTROY)
            {
                self->_dxHost.Detach();
                if (self->_hWnd.get() == hwnd)
                {
                    self->_hWnd.release();
                }
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
                if (! self->_done)
                {
                    self->_done   = true;
                    self->_result = S_FALSE;
                }
            }
            if (message == WM_SIZE || message == WM_DPICHANGED)
            {
                self->Layout();
            }
            return dxResult;
        }

        switch (message)
        {
            case WM_CREATE: return self->OnCreate(hwnd) ? 0 : -1;
            case WM_SIZE: self->Layout(); return 0;
            case WM_DPICHANGED:
            {
                const auto* suggested = reinterpret_cast<const RECT*>(lParam);
                if (suggested)
                {
                    SetWindowPos(hwnd,
                                 nullptr,
                                 suggested->left,
                                 suggested->top,
                                 suggested->right - suggested->left,
                                 suggested->bottom - suggested->top,
                                 SWP_NOZORDER | SWP_NOACTIVATE);
                }
                self->Layout();
                return 0;
            }
            case WM_ERASEBKGND: return 1;
            case WM_NCACTIVATE: ApplyTitleBarTheme(hwnd, self->_theme, wParam != FALSE); return DefWindowProcW(hwnd, message, wParam, lParam);
            case WM_CLOSE: self->Close(); return 0;
            case WM_NCDESTROY:
                self->_dxHost.Detach();
                if (self->_hWnd.get() == hwnd)
                {
                    self->_hWnd.release();
                }
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
                if (! self->_done)
                {
                    self->_done   = true;
                    self->_result = S_FALSE;
                }
                break;
        }

        return DefWindowProcW(hwnd, message, wParam, lParam);
    }

private:
    [[nodiscard]] static HRESULT EnsureWindowClass() noexcept
    {
        static ATOM atom = 0;
        if (atom != 0)
        {
            return S_OK;
        }

        WNDCLASSEXW wc{};
        wc.cbSize        = sizeof(wc);
        wc.lpfnWndProc   = AboutDialogWindow::WndProc;
        wc.hInstance     = g_hInstance;
        wc.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
        wc.lpszClassName = kAboutDialogWindowClassName;
        wc.style         = CS_DBLCLKS;

        atom = RegisterClassExW(&wc);
        return atom != 0 ? S_OK : HRESULT_FROM_WIN32(GetLastError());
    }

    [[nodiscard]] bool OnCreate(HWND hwnd) noexcept
    {
        const DxUi::Failure::Scope failureScope;
        if (! _dxHost.Attach(hwnd))
        {
            return false;
        }

        BuildUi();
        ApplyTheme();
        Layout();
        _dxHost.SetDefaultButton(_okButton);
        _dxHost.SetCancelButton(_okButton);
        _dxHost.SetFocusControl(_okButton);
        return true;
    }

    void BuildUi() noexcept
    {
        if (_root)
        {
            return;
        }

        using namespace DxUi;

        _rootStorage = std::make_unique<Panel>();
        _root        = _rootStorage.get();

        _titleLabel = _root->AddChild<Label>(L"RedSalamander");
        _titleLabel->SetFontRole(FontRole::Header);
        _titleLabel->SetAlignment(DWRITE_TEXT_ALIGNMENT_LEADING);

        _versionLabel = _root->AddChild<Label>(std::wstring(REDSALAMANDER_TEXT_VERSION));
        _versionLabel->SetAlignment(DWRITE_TEXT_ALIGNMENT_LEADING);

        _copyrightLabel = _root->AddChild<Label>(VERSINFO_COPYRIGHT);
        _copyrightLabel->SetAlignment(DWRITE_TEXT_ALIGNMENT_LEADING);

        _okButton = _root->AddChild<Button>(LoadStringResource(nullptr, IDS_BTN_OK));
        _okButton->SetPrimary(true);
        _okButton->SetMnemonic(L'O');
        _okButton->SetOnClick([this] { Close(); });

        _dxHost.SetRoot(std::move(_rootStorage));
    }

    void ApplyTheme() noexcept
    {
        _dxHost.SetTheme(MakeAppThemeDxPalette(_theme));
        if (_hWnd)
        {
            ApplyTitleBarTheme(_hWnd.get(), _theme, GetActiveWindow() == _hWnd.get());
        }
    }

    void Layout() noexcept
    {
        if (! _root)
        {
            return;
        }

        const D2D1_RECT_F bounds = _dxHost.GetClientBoundsDip();
        _root->SetBounds(bounds);

        const float left         = 24.0f;
        const float right        = bounds.right - 24.0f;
        const float contentWidth = (std::max)(0.0f, right - left);

        _titleLabel->SetBounds(D2D1::RectF(left, 22.0f, left + contentWidth, 50.0f));
        _versionLabel->SetBounds(D2D1::RectF(left, 62.0f, left + contentWidth, 84.0f));
        _copyrightLabel->SetBounds(D2D1::RectF(left, 88.0f, left + contentWidth, 110.0f));

        const float buttonWidth  = 92.0f;
        const float buttonHeight = 32.0f;
        const float buttonRight  = bounds.right - 24.0f;
        const float buttonTop    = bounds.bottom - 24.0f - buttonHeight;
        _okButton->SetBounds(D2D1::RectF(buttonRight - buttonWidth, buttonTop, buttonRight, buttonTop + buttonHeight));
    }

    void Close() noexcept
    {
        if (_done)
        {
            return;
        }

        _done   = true;
        _result = S_OK;
        if (_hWnd && IsWindow(_hWnd.get()) != FALSE)
        {
            _hWnd.reset();
        }
    }

private:
    HWND _ownerWindow = nullptr;
    AppTheme _theme{};
    wil::unique_hwnd _hWnd;
    DxUi::WindowHost _dxHost;
    std::unique_ptr<DxUi::Panel> _rootStorage;
    DxUi::Panel* _root           = nullptr;
    DxUi::Label* _titleLabel     = nullptr;
    DxUi::Label* _versionLabel   = nullptr;
    DxUi::Label* _copyrightLabel = nullptr;
    DxUi::Button* _okButton      = nullptr;
    bool _done                   = false;
    HRESULT _result              = S_FALSE;
};

[[nodiscard]] HRESULT ShowAboutDialog(HWND ownerWindow, const AppTheme& theme) noexcept
{
    AboutDialogWindow dialog(ownerWindow, theme);
    return dialog.ShowModal();
}

class FatalErrorDialogWindow final
{
public:
    FatalErrorDialogWindow(HWND ownerWindow, const AppTheme& theme, std::wstring caption, std::wstring message) noexcept
        : _ownerWindow(NormalizeOwnedWindow(ownerWindow)),
          _theme(theme),
          _caption(std::move(caption)),
          _message(std::move(message))
    {
    }

    FatalErrorDialogWindow(const FatalErrorDialogWindow&)            = delete;
    FatalErrorDialogWindow& operator=(const FatalErrorDialogWindow&) = delete;
    FatalErrorDialogWindow(FatalErrorDialogWindow&&)                 = delete;
    FatalErrorDialogWindow& operator=(FatalErrorDialogWindow&&)      = delete;

    [[nodiscard]] HRESULT ShowModal() noexcept
    {
        const HRESULT classHr = EnsureWindowClass();
        if (FAILED(classHr))
        {
            return classHr;
        }

        const std::wstring caption = _caption.empty() ? LoadEmbeddedStringResource(nullptr, IDS_APP_TITLE) : _caption;
        Common::ModalWindowShell modalShell(_ownerWindow);
        Common::ModalWindowCreateOptions createOptions;
        createOptions.instance        = g_hInstance;
        createOptions.className       = kFatalErrorDialogWindowClassName;
        createOptions.caption         = caption.c_str();
        createOptions.clientWidthDip  = 480;
        createOptions.clientHeightDip = 220;
        createOptions.createParameter = this;

        HWND hwnd{};
        const HRESULT createHr = modalShell.CreateCentered(createOptions, hwnd);
        if (FAILED(createHr))
        {
            return createHr;
        }
        if (! _hWnd)
        {
            _hWnd.reset(hwnd);
        }

        static_cast<void>(_dxHost.PrimeForShow());
        return modalShell.ShowAndRun(_hWnd.get(), _done, _result, L"Fatal Error");
    }

    static LRESULT CALLBACK WndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept
    {
        if (message == WM_NCCREATE)
        {
            auto* cs   = reinterpret_cast<CREATESTRUCTW*>(lParam);
            auto* self = static_cast<FatalErrorDialogWindow*>(cs ? cs->lpCreateParams : nullptr);
            if (! self)
            {
                return FALSE;
            }

            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
            if (! self->_hWnd)
            {
                self->_hWnd.reset(hwnd);
            }
        }

        auto* self = reinterpret_cast<FatalErrorDialogWindow*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
        if (! self)
        {
            return DefWindowProcW(hwnd, message, wParam, lParam);
        }

        bool handled     = false;
        LRESULT dxResult = 0;
        if (message != WM_CREATE)
        {
            dxResult = self->_dxHost.HandleMessage(hwnd, message, wParam, lParam, handled);
        }
        if (handled)
        {
            if (message == WM_NCDESTROY)
            {
                self->_dxHost.Detach();
                if (self->_hWnd.get() == hwnd)
                {
                    self->_hWnd.release();
                }
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
                if (! self->_done)
                {
                    self->_done   = true;
                    self->_result = S_FALSE;
                }
            }
            if (message == WM_SIZE || message == WM_DPICHANGED)
            {
                self->Layout();
            }
            return dxResult;
        }

        switch (message)
        {
            case WM_CREATE: return self->OnCreate(hwnd) ? 0 : -1;
#ifdef ENABLE_TESTS
            case kFatalErrorDialogDebugGetSnapshotMessage:
            {
                auto* snapshot = reinterpret_cast<FatalErrorDialogDebugSnapshot*>(lParam);
                return (snapshot && self->DebugGetSnapshot(*snapshot)) ? TRUE : FALSE;
            }
            case kFatalErrorDialogDebugScrollByWheelMessage: return self->DebugScrollByWheelDetents(static_cast<int>(wParam)) ? TRUE : FALSE;
#endif
            case WM_SIZE: self->Layout(); return 0;
            case WM_DPICHANGED:
            {
                const auto* suggested = reinterpret_cast<const RECT*>(lParam);
                if (suggested)
                {
                    SetWindowPos(hwnd,
                                 nullptr,
                                 suggested->left,
                                 suggested->top,
                                 suggested->right - suggested->left,
                                 suggested->bottom - suggested->top,
                                 SWP_NOZORDER | SWP_NOACTIVATE);
                }
                self->Layout();
                return 0;
            }
            case WM_ERASEBKGND: return 1;
            case WM_NCACTIVATE: ApplyTitleBarTheme(hwnd, self->_theme, wParam != FALSE); return DefWindowProcW(hwnd, message, wParam, lParam);
            case WM_CLOSE: self->Close(); return 0;
            case WM_NCDESTROY:
                self->_dxHost.Detach();
                if (self->_hWnd.get() == hwnd)
                {
                    self->_hWnd.release();
                }
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
                if (! self->_done)
                {
                    self->_done   = true;
                    self->_result = S_FALSE;
                }
                break;
        }

        return DefWindowProcW(hwnd, message, wParam, lParam);
    }

private:
    [[nodiscard]] static HRESULT EnsureWindowClass() noexcept
    {
        static ATOM atom = 0;
        if (atom != 0)
        {
            return S_OK;
        }

        WNDCLASSEXW wc{};
        wc.cbSize        = sizeof(wc);
        wc.lpfnWndProc   = FatalErrorDialogWindow::WndProc;
        wc.hInstance     = g_hInstance;
        wc.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
        wc.lpszClassName = kFatalErrorDialogWindowClassName;
        wc.style         = CS_DBLCLKS;

        atom = RegisterClassExW(&wc);
        return atom != 0 ? S_OK : HRESULT_FROM_WIN32(GetLastError());
    }

    [[nodiscard]] bool OnCreate(HWND hwnd) noexcept
    {
        const DxUi::Failure::Scope failureScope;
        if (! _dxHost.Attach(hwnd))
        {
            return false;
        }

        BuildUi();
        ApplyTheme();
        Layout();
        _dxHost.SetDefaultButton(_okButton);
        _dxHost.SetCancelButton(_okButton);
        _dxHost.SetFocusControl(_okButton);
        return true;
    }

    void BuildUi()
    {
        if (_root)
        {
            return;
        }

        using namespace DxUi;

        _rootStorage = std::make_unique<Panel>();
        _root        = _rootStorage.get();

        _messageField = _root->AddChild<TextField>(_message);
        _messageField->SetAccessibleName(! _caption.empty() ? _caption : LoadStringResource(nullptr, IDS_FATAL_ERROR_CAPTION));
        _messageField->SetMultiline(true);
        _messageField->SetReadOnly(true);

        _okButton = _root->AddChild<Button>(LoadStringResource(nullptr, IDS_BTN_OK));
        _okButton->SetPrimary(true);
        _okButton->SetMnemonic(L'O');
        _okButton->SetOnClick([this] { Close(); });

        _dxHost.SetRoot(std::move(_rootStorage));
    }

    void ApplyTheme() noexcept
    {
        _dxHost.SetTheme(MakeAppThemeDxPalette(_theme));
        if (_hWnd)
        {
            ApplyTitleBarTheme(_hWnd.get(), _theme, GetActiveWindow() == _hWnd.get());
        }
    }

    void Layout() noexcept
    {
        if (! _root)
        {
            return;
        }

        const D2D1_RECT_F bounds = _dxHost.GetClientBoundsDip();
        _root->SetBounds(bounds);

        const float outerPadding  = 16.0f;
        const float buttonWidth   = 92.0f;
        const float buttonHeight  = 32.0f;
        const float buttonBottom  = bounds.bottom - outerPadding;
        const float buttonTop     = buttonBottom - buttonHeight;
        const float buttonRight   = bounds.right - outerPadding;
        const float contentTop    = outerPadding;
        const float contentBottom = (std::max)(contentTop, buttonTop - 12.0f);

        _messageField->SetBounds(D2D1::RectF(outerPadding, contentTop, bounds.right - outerPadding, contentBottom));
        _okButton->SetBounds(D2D1::RectF(buttonRight - buttonWidth, buttonTop, buttonRight, buttonBottom));
    }

#ifdef ENABLE_TESTS
    [[nodiscard]] bool DebugGetSnapshot(FatalErrorDialogDebugSnapshot& out) const noexcept
    {
        const HWND hwnd             = _hWnd.get();
        out.usesDxUiHost            = hwnd && ::IsWindow(hwnd) != FALSE;
        out.visibleChildWindowCount = hwnd ? CountVisibleOwnedDialogChildWindows(hwnd) : 0u;
        out.themeDark               = _theme.dark;
        out.themeHighContrast       = _theme.highContrast;
        out.themeRainbow            = _theme.menu.rainbowMode;
        DxUi::TextFieldDebugMultilineState multilineState{};
        if (_messageField && _messageField->DebugGetMultilineState(_dxHost, multilineState))
        {
            out.bodyFirstVisibleLine    = multilineState.firstVisibleLine;
            out.bodyVisibleLineCount    = multilineState.visibleLineCount;
            out.bodyTotalLineCount      = multilineState.totalLineCount;
            out.bodyCanScrollVertically = multilineState.canScrollVertically;
        }
        if (_messageField)
        {
            const auto bodyStyle = DxUi::ResolveTextFieldVisualStyle(_dxHost.GetTheme(),
                                                                     _messageField->IsEnabled(),
                                                                     _messageField->IsHovered(),
                                                                     _messageField->HasFocus(),
                                                                     _messageField->HasFocus() && _dxHost.IsKeyboardFocusVisible());
            out.bodyFillArgb     = PackArgb(bodyStyle.fill);
            out.bodyTextArgb     = PackArgb(bodyStyle.text);
        }
        out.renderCount        = _dxHost.DebugGetRenderCount();
        out.resizeCount        = _dxHost.DebugGetResizeCount();
        out.resizeFailureCount = _dxHost.DebugGetResizeFailureCount();
        out.messageText        = _message;
        return out.usesDxUiHost;
    }

    [[nodiscard]] bool DebugScrollByWheelDetents(int detents) noexcept
    {
        const HWND hwnd = _hWnd.get();
        if (! hwnd || ::IsWindow(hwnd) == FALSE || ! _messageField)
        {
            return false;
        }

        if (::IsIconic(hwnd))
        {
            ::ShowWindow(hwnd, SW_RESTORE);
        }

        const float wheelDelta = detents > 0 ? static_cast<float>(WHEEL_DELTA) : -static_cast<float>(WHEEL_DELTA);
        const int stepCount    = detents > 0 ? detents : -detents;
        for (int remaining = stepCount; remaining > 0; --remaining)
        {
            if (! _messageField->OnMouseWheel(_dxHost, D2D1::Point2F(0.0f, 0.0f), wheelDelta, 0u))
            {
                return false;
            }
        }
        return true;
    }
#endif

    void Close() noexcept
    {
        if (_done)
        {
            return;
        }

        _done   = true;
        _result = S_OK;
        if (_hWnd && IsWindow(_hWnd.get()) != FALSE)
        {
            _hWnd.reset();
        }
    }

private:
    HWND _ownerWindow = nullptr;
    AppTheme _theme{};
    std::wstring _caption;
    std::wstring _message;
    wil::unique_hwnd _hWnd;
    DxUi::WindowHost _dxHost;
    std::unique_ptr<DxUi::Panel> _rootStorage;
    DxUi::Panel* _root             = nullptr;
    DxUi::TextField* _messageField = nullptr;
    DxUi::Button* _okButton        = nullptr;
    bool _done                     = false;
    HRESULT _result                = S_FALSE;
};

#ifdef ENABLE_TESTS
bool g_runFileOpsSelfTest            = false;
bool g_runCompareDirectoriesSelfTest = false;
bool g_runCommandsSelfTest           = false;
#endif // ENABLE_TESTS

[[nodiscard]] bool IsRunningAnySelfTest() noexcept
{
#ifdef ENABLE_TESTS
    return g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest;
#else
    return false;
#endif
}

// Known folder GUID for OneDrive root (aka "SkyDrive").
constexpr GUID kKnownFolderIdOneDrive = {
    0xA52BBA46,
    0xE9E1,
    0x435F,
    {0xB3, 0xD9, 0x28, 0xDA, 0xA6, 0x48, 0xC0, 0xF6},
};

void ShowFatalErrorDialog(HWND owner, const wchar_t* caption, const wchar_t* message) noexcept
{
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"ShowFatalErrorDialog: suppressed fatal-error modal during self-test.");
        OutputDebugStringW(L"ShowFatalErrorDialog: suppressed fatal-error modal during self-test.\n");
        if (caption && *caption)
        {
            OutputDebugStringW(caption);
            OutputDebugStringW(L"\n");
        }
        if (message && *message)
        {
            OutputDebugStringW(message);
            OutputDebugStringW(L"\n");
        }
        return;
    }
#endif

    const AppTheme theme = ResolveConfiguredTheme();
    FatalErrorDialogWindow dialog(owner, theme, caption ? std::wstring(caption) : std::wstring(), message ? std::wstring(message) : std::wstring());
    static_cast<void>(dialog.ShowModal());
}

HMENU g_mainMenuHandle       = nullptr;
HMENU g_filesMenu            = nullptr;
HMENU g_viewMenu             = nullptr;
HMENU g_editMenu             = nullptr;
HMENU g_editAdvancedMenu     = nullptr;
HMENU g_viewThemeMenu        = nullptr;
HMENU g_viewPluginsMenu      = nullptr;
HMENU g_viewWithMenu         = nullptr;
HMENU g_editWithMenu         = nullptr;
HMENU g_newTemplateMenu      = nullptr;
HMENU g_userMenu             = nullptr;
HMENU g_openFileExplorerMenu = nullptr;

std::unordered_map<UINT, std::wstring> g_viewWithMenuIdToActionId;
std::unordered_map<UINT, std::wstring> g_editWithMenuIdToActionId;
std::unordered_map<UINT, std::wstring> g_newTemplateMenuIdToTemplateId;
std::unordered_map<UINT, std::wstring> g_userMenuIdToActionId;

bool g_menuBarVisible          = true;
bool g_menuBarTemporarilyShown = false;
bool g_functionBarVisible      = true;

struct FullScreenState
{
    bool active        = false;
    DWORD savedStyle   = 0;
    DWORD savedExStyle = 0;
    WINDOWPLACEMENT savedPlacement{};
};
FullScreenState g_fullScreenState{};

void ToggleFullScreen(HWND hWnd) noexcept;

constexpr UINT_PTR kFunctionBarPressedKeyClearTimerId = 1001u;
constexpr UINT kFunctionBarPressedKeyClearDelayMs     = 200u;
std::optional<uint32_t> g_functionBarPressedKey;
std::optional<uint32_t> g_functionBarPressedKeyClearPending;

#ifdef ENABLE_TESTS
#include "Common.Tests.Runner.h"

constexpr UINT_PTR kFileOpsSelfTestTimerId     = 1002u;
constexpr UINT kFileOpsSelfTestTimerIntervalMs = 50u;
constexpr UINT kCommandsSelfTestStartMessage   = WM_APP + 0x6A;
constexpr std::wstring_view kSelfTestRunMutexPrefix{L"Local\\RedSalamander_SelfTestRun_"};
int g_selfTestExitCode = 0;
SelfTest::SelfTestOptions g_selfTestOptions{};
SelfTest::SelfTestRunResult g_selfTestRunResult{};
std::optional<std::chrono::time_point<std::chrono::steady_clock>> g_selfTestRunStart{};
bool g_selfTestRunFinalized = false;
wil::unique_handle g_selfTestRunMutex;
std::vector<std::wstring> g_fileOpsSelfTestRunFilters;
std::vector<uint32_t> g_fileOpsSelfTestRunRepeatIndexes;
std::vector<SelfTest::SelfTestCaseExecution> g_fileOpsSelfTestExpectedCases;
size_t g_fileOpsSelfTestRunIndex = 0;
SelfTest::SelfTestSuiteResult g_fileOpsSelfTestAggregateResult{};
bool g_fileOpsSelfTestStartPending = false;

struct FileOpsRepeatedRunPlan final
{
    std::vector<std::wstring> filters;
    std::vector<uint32_t> repeatIndexes;
};

struct FileOpsExecutionPlan final
{
    std::vector<std::wstring> filters;
    std::vector<uint32_t> repeatIndexes;
    std::vector<SelfTest::SelfTestCaseExecution> expectedCases;
};

[[nodiscard]] uint64_t HashSelfTestRootForMutex(std::wstring_view value) noexcept
{
    uint64_t hash = 14695981039346656037ull;
    for (const wchar_t ch : value)
    {
        const wchar_t folded = static_cast<wchar_t>(std::towlower(ch));
        hash ^= static_cast<uint64_t>(folded);
        hash *= 1099511628211ull;
    }
    return hash;
}

[[nodiscard]] std::array<wchar_t, 64> BuildSelfTestRunMutexName() noexcept
{
    std::array<wchar_t, 64> name{};
    const std::wstring& root = SelfTest::SelfTestRoot().native();
    const uint64_t rootHash  = HashSelfTestRootForMutex(root);
    const auto result        = std::format_to_n(name.data(), static_cast<std::ptrdiff_t>(name.size() - 1), L"{}{:016X}", kSelfTestRunMutexPrefix, rootHash);
    *result.out              = L'\0';
    return name;
}

[[nodiscard]] bool TryAcquireSelfTestRunMutex() noexcept
{
    if (g_selfTestRunMutex)
    {
        return true;
    }

    SetLastError(ERROR_SUCCESS);
    const std::array<wchar_t, 64> mutexName = BuildSelfTestRunMutexName();
    wil::unique_handle mutex(::CreateMutexW(nullptr, FALSE, mutexName.data()));
    if (! mutex)
    {
        Debug::ErrorWithLastError(L"CreateMutexW failed for the self-test run guard.");
        return false;
    }

    if (GetLastError() == ERROR_ALREADY_EXISTS)
    {
        Debug::Error(L"Another RedSalamander self-test run is already active. Refusing to start a parallel self-test instance.");
        return false;
    }

    g_selfTestRunMutex = std::move(mutex);
    return true;
}

[[nodiscard]] std::wstring GetSelfTestUtcIso8601() noexcept
{
    const std::chrono::system_clock::time_point now = std::chrono::system_clock::now();
    const std::time_t nowUtc                        = std::chrono::system_clock::to_time_t(now);
    tm utc{};
    if (gmtime_s(&utc, &nowUtc) != 0)
    {
        return {};
    }

    const auto nowMs      = std::chrono::duration_cast<std::chrono::milliseconds>(now.time_since_epoch());
    const auto millisPart = nowMs.count() % 1000;

    return std::format(
        L"{0:04}-{1:02}-{2:02}T{3:02}:{4:02}:{5:02}.{6:03}Z", utc.tm_year + 1900, utc.tm_mon + 1, utc.tm_mday, utc.tm_hour, utc.tm_min, utc.tm_sec, millisPart);
}

[[nodiscard]] std::wstring_view GetSelfTestArchiveArea() noexcept
{
    const int count = (g_runFileOpsSelfTest ? 1 : 0) + (g_runCompareDirectoriesSelfTest ? 1 : 0) + (g_runCommandsSelfTest ? 1 : 0);
    if (count != 1)
    {
        return L"SelfTest";
    }

    if (g_runFileOpsSelfTest)
    {
        return L"FileOps";
    }
    if (g_runCompareDirectoriesSelfTest)
    {
        return L"CompareDirectories";
    }
    if (g_runCommandsSelfTest)
    {
        return L"Commands";
    }

    return L"SelfTest";
}

void FinalizeSelfTestRun() noexcept
{
    if (g_selfTestRunFinalized || ! g_selfTestRunStart.has_value())
    {
        return;
    }

    const auto now                   = std::chrono::steady_clock::now();
    g_selfTestRunResult.durationMs   = static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::milliseconds>(now - g_selfTestRunStart.value()).count());
    g_selfTestRunResult.failFast     = g_selfTestOptions.failFast;
    g_selfTestRunResult.timeoutScale = g_selfTestOptions.timeoutScale;
    g_selfTestRunResult.caseFilter   = g_selfTestOptions.caseFilter;
    g_selfTestRunResult.repeatCount  = g_selfTestOptions.repeatCount;
    g_selfTestRunResult.shuffleSeed  = g_selfTestOptions.shuffleSeed;

    const std::filesystem::path runJsonPath = SelfTest::SelfTestRoot() / L"last_run" / L"results.json";
    SelfTest::WriteRunJson(g_selfTestRunResult, runJsonPath);
    SelfTest::TryArchiveLastRunToRepo(GetSelfTestArchiveArea(), g_selfTestExitCode, g_selfTestRunResult.durationMs, &g_selfTestRunResult);
    g_selfTestRunMutex.reset();
    g_selfTestRunFinalized = true;
}

void RecordSelfTestUnhandledExceptionCrash(DWORD exceptionCode, const wchar_t* exceptionName) noexcept
{
    if (g_selfTestRunFinalized)
    {
        return;
    }

    const std::wstring crashReason =
        std::format(L"crashed: unhandled exception code=0x{:08X} name={}", static_cast<unsigned>(exceptionCode), exceptionName ? exceptionName : L"unknown");
    SelfTest::MarkInFlightSelfTestCaseCrashed(g_selfTestRunResult, crashReason);
    if (g_selfTestRunStart.has_value())
    {
        const auto now                 = std::chrono::steady_clock::now();
        g_selfTestRunResult.durationMs = static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::milliseconds>(now - g_selfTestRunStart.value()).count());
    }
    g_selfTestRunResult.failFast     = g_selfTestOptions.failFast;
    g_selfTestRunResult.timeoutScale = g_selfTestOptions.timeoutScale;
    g_selfTestRunResult.caseFilter   = g_selfTestOptions.caseFilter;
    g_selfTestRunResult.repeatCount  = g_selfTestOptions.repeatCount;
    g_selfTestRunResult.shuffleSeed  = g_selfTestOptions.shuffleSeed;

    const std::filesystem::path runJsonPath = SelfTest::SelfTestRoot() / L"last_run" / L"results.json";
    SelfTest::WriteRunJson(g_selfTestRunResult, runJsonPath);
    SelfTest::TryArchiveLastRunToRepo(GetSelfTestArchiveArea(), -1, g_selfTestRunResult.durationMs, &g_selfTestRunResult);
    g_selfTestRunMutex.reset();
    g_selfTestRunFinalized = true;
}

void TraceSelfTestExitCode(std::wstring_view source, int exitCode) noexcept
{
    SelfTest::AppendSelfTestTrace(std::format(L"{}: exit_code={}", source, exitCode));
}

void MergeRepeatedSelfTestCase(SelfTest::SelfTestCaseResult& target, const SelfTest::SelfTestCaseResult& source) noexcept
{
    target.durationMs += source.durationMs;

    if (target.status == SelfTest::SelfTestCaseResult::Status::crashed || source.status == SelfTest::SelfTestCaseResult::Status::crashed)
    {
        target.status = SelfTest::SelfTestCaseResult::Status::crashed;
        if (source.status == SelfTest::SelfTestCaseResult::Status::crashed && ! source.reason.empty())
        {
            target.reason = source.reason;
        }
        else if (target.reason.empty())
        {
            target.reason = source.reason;
        }
        return;
    }

    if (target.status == SelfTest::SelfTestCaseResult::Status::failed || source.status == SelfTest::SelfTestCaseResult::Status::failed)
    {
        target.status = SelfTest::SelfTestCaseResult::Status::failed;
        if (source.status == SelfTest::SelfTestCaseResult::Status::failed && ! source.reason.empty())
        {
            target.reason = source.reason;
        }
        else if (target.reason.empty())
        {
            target.reason = source.reason;
        }
        return;
    }

    if (target.status == SelfTest::SelfTestCaseResult::Status::passed || source.status == SelfTest::SelfTestCaseResult::Status::passed)
    {
        target.status = SelfTest::SelfTestCaseResult::Status::passed;
        target.reason.clear();
        return;
    }

    target.status = SelfTest::SelfTestCaseResult::Status::skipped;
    if (source.status == SelfTest::SelfTestCaseResult::Status::skipped && ! source.reason.empty())
    {
        target.reason = source.reason;
    }
}

[[nodiscard]] FileOpsRepeatedRunPlan BuildFileOpsRepeatedRunPlan(std::span<const std::wstring> baseFilters, uint32_t repeatCount)
{
    const uint32_t boundedRepeatCount = std::max(1u, repeatCount);
    FileOpsRepeatedRunPlan plan{};
    plan.filters.reserve(baseFilters.size() * static_cast<size_t>(boundedRepeatCount));
    plan.repeatIndexes.reserve(plan.filters.capacity());

    for (uint32_t repeatIndex = 1u; repeatIndex <= boundedRepeatCount; ++repeatIndex)
    {
        for (const std::wstring& filter : baseFilters)
        {
            plan.filters.push_back(filter);
            plan.repeatIndexes.push_back(repeatIndex);
        }
    }

    return plan;
}

[[nodiscard]] std::vector<SelfTest::SelfTestCaseExecution> BuildFileOpsRepeatedExpectedCases(std::span<const std::wstring> baseExpectedCases,
                                                                                             uint32_t repeatCount)
{
    const uint32_t boundedRepeatCount = std::max(1u, repeatCount);
    std::vector<SelfTest::SelfTestCaseExecution> expected;
    expected.reserve(baseExpectedCases.size() * static_cast<size_t>(boundedRepeatCount));

    for (uint32_t repeatIndex = 1u; repeatIndex <= boundedRepeatCount; ++repeatIndex)
    {
        for (const std::wstring& name : baseExpectedCases)
        {
            expected.push_back(SelfTest::SelfTestCaseExecution{.name = name, .repeatIndex = repeatIndex});
        }
    }

    return expected;
}

[[nodiscard]] bool IsFileOpsStructuralCaseName(std::wstring_view name) noexcept
{
    return name == L"Setup" || name == L"Cleanup_RestorePluginConfig";
}

[[nodiscard]] FileOpsExecutionPlan BuildFileOpsExecutionPlan(std::span<const std::wstring> baseFilters,
                                                             std::span<const std::wstring> baseExpectedCases,
                                                             const SelfTest::SelfTestOptions& options)
{
    FileOpsExecutionPlan plan{};
    if (! options.shuffleSeed.has_value())
    {
        FileOpsRepeatedRunPlan repeatedPlan = BuildFileOpsRepeatedRunPlan(baseFilters, options.repeatCount);
        plan.filters                        = std::move(repeatedPlan.filters);
        plan.repeatIndexes                  = std::move(repeatedPlan.repeatIndexes);
        plan.expectedCases                  = BuildFileOpsRepeatedExpectedCases(baseExpectedCases, options.repeatCount);
        return plan;
    }

    std::vector<std::wstring> declaredCases;
    declaredCases.reserve(baseExpectedCases.size());
    for (const std::wstring& name : baseExpectedCases)
    {
        if (! IsFileOpsStructuralCaseName(name))
        {
            declaredCases.push_back(name);
        }
    }

    SelfTest::SelfTestOptions orderOptions = options;
    orderOptions.caseFilter.clear();
    const std::vector<SelfTest::SelfTestCaseExecution> executionOrder = SelfTest::BuildSelfTestCaseExecutionOrder(orderOptions, declaredCases);

    plan.filters.reserve(executionOrder.size());
    plan.repeatIndexes.reserve(executionOrder.size());
    for (const SelfTest::SelfTestCaseExecution& execution : executionOrder)
    {
        plan.filters.push_back(execution.name);
        plan.repeatIndexes.push_back(execution.repeatIndex);
    }

    const uint32_t boundedRepeatCount = std::max(1u, options.repeatCount);
    plan.expectedCases.reserve(executionOrder.size() + (static_cast<size_t>(boundedRepeatCount) * 2u));
    for (uint32_t repeatIndex = 1u; repeatIndex <= boundedRepeatCount; ++repeatIndex)
    {
        plan.expectedCases.push_back(SelfTest::SelfTestCaseExecution{.name = L"Setup", .repeatIndex = repeatIndex});
        for (const SelfTest::SelfTestCaseExecution& execution : executionOrder)
        {
            if (execution.repeatIndex == repeatIndex)
            {
                plan.expectedCases.push_back(execution);
            }
        }
        plan.expectedCases.push_back(SelfTest::SelfTestCaseExecution{.name = L"Cleanup_RestorePluginConfig", .repeatIndex = repeatIndex});
    }

    SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::FileOperations,
                               std::format(L"FileOpsSelfTest: explicit execution order count={} repeat={} shuffleSeed={}",
                                           executionOrder.size(),
                                           options.repeatCount,
                                           options.shuffleSeed.has_value() ? std::format(L"{}", options.shuffleSeed.value()) : std::wstring(L"none")));

    return plan;
}

void MergeRepeatedSelfTestSuite(SelfTest::SelfTestSuiteResult& aggregate,
                                SelfTest::SelfTestSuite suite,
                                const SelfTest::SelfTestSuiteResult& current,
                                uint32_t repeatIndex) noexcept
{
    aggregate.suite = suite;
    aggregate.durationMs += current.durationMs;
    if (aggregate.failureMessage.empty() && ! current.failureMessage.empty())
    {
        aggregate.failureMessage = current.failureMessage;
    }

    for (auto item : current.cases)
    {
        item.repeatIndex = repeatIndex;
        const auto it    = std::find_if(aggregate.cases.begin(), aggregate.cases.end(), [&](const SelfTest::SelfTestCaseResult& existing) noexcept {
            return existing.name == item.name && existing.repeatIndex == item.repeatIndex;
        });
        if (it == aggregate.cases.end())
        {
            aggregate.cases.push_back(item);
            continue;
        }

        MergeRepeatedSelfTestCase(*it, item);
    }
}

void FinalizeRepeatedSelfTestAggregateResult(SelfTest::SelfTestSuiteResult& aggregate,
                                             const std::vector<SelfTest::SelfTestCaseExecution>& expectedCases,
                                             bool stoppedEarly) noexcept
{
    std::vector<SelfTest::SelfTestCaseResult> orderedCases;
    orderedCases.reserve(expectedCases.size());

    for (const SelfTest::SelfTestCaseExecution& expectedCase : expectedCases)
    {
        const auto it = std::find_if(aggregate.cases.begin(), aggregate.cases.end(), [&](const SelfTest::SelfTestCaseResult& item) noexcept {
            return item.name == expectedCase.name && item.repeatIndex == expectedCase.repeatIndex;
        });
        if (it != aggregate.cases.end())
        {
            orderedCases.push_back(*it);
            continue;
        }

        SelfTest::SelfTestCaseResult skipped{};
        skipped.name        = expectedCase.name;
        skipped.status      = SelfTest::SelfTestCaseResult::Status::skipped;
        skipped.durationMs  = 0;
        skipped.repeatIndex = expectedCase.repeatIndex;
        skipped.reason      = stoppedEarly ? L"not executed (suite stopped early)" : L"not executed";
        orderedCases.push_back(std::move(skipped));
    }

    aggregate.cases   = std::move(orderedCases);
    aggregate.passed  = 0;
    aggregate.failed  = 0;
    aggregate.skipped = 0;
    aggregate.failureMessage.clear();

    for (const auto& item : aggregate.cases)
    {
        switch (item.status)
        {
            case SelfTest::SelfTestCaseResult::Status::passed: ++aggregate.passed; break;
            case SelfTest::SelfTestCaseResult::Status::failed:
            case SelfTest::SelfTestCaseResult::Status::crashed:
                ++aggregate.failed;
                if (aggregate.failureMessage.empty() && ! item.reason.empty())
                {
                    aggregate.failureMessage = item.reason;
                }
                break;
            case SelfTest::SelfTestCaseResult::Status::skipped: ++aggregate.skipped; break;
        }
    }
}

bool RunCompareDirectoriesSelfTestPlan(const SelfTest::SelfTestOptions& options, SelfTest::SelfTestSuiteResult* outResult) noexcept
{
    if (! SelfTest::ShouldUseExplicitCaseExecutionOrder(options))
    {
        return CompareDirectoriesSelfTest::Run(options, outResult);
    }

    const std::vector<std::wstring> declaredCases                     = CompareDirectoriesSelfTest::ListCases(options);
    const std::vector<SelfTest::SelfTestCaseExecution> executionOrder = SelfTest::BuildSelfTestCaseExecutionOrder(options, declaredCases);
    SelfTest::SelfTestSuiteResult aggregate{};
    aggregate.suite = SelfTest::SelfTestSuite::CompareDirectories;
    SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories,
                               std::format(L"CompareSelfTest: explicit execution order count={} repeat={} shuffleSeed={}",
                                           executionOrder.size(),
                                           options.repeatCount,
                                           options.shuffleSeed.has_value() ? std::format(L"{}", options.shuffleSeed.value()) : std::wstring(L"none")));

    bool stoppedEarly = false;
    for (const SelfTest::SelfTestCaseExecution& execution : executionOrder)
    {
        SelfTest::SelfTestOptions caseOptions     = options;
        caseOptions.caseFilter                    = execution.name;
        caseOptions.repeatCount                   = 1u;
        caseOptions.repeatIndex                   = execution.repeatIndex;
        caseOptions.writeJsonSummary              = false;
        caseOptions.classifierProofSuiteContext   = true;
        caseOptions.classifierProofShuffleContext = options.shuffleSeed.has_value();
        caseOptions.shuffleSeed.reset();

        SelfTest::SelfTestSuiteResult current{};
        const bool passed = CompareDirectoriesSelfTest::Run(caseOptions, &current);
        MergeRepeatedSelfTestSuite(aggregate, SelfTest::SelfTestSuite::CompareDirectories, current, execution.repeatIndex);
        if (! passed)
        {
            stoppedEarly = options.failFast;
            if (options.failFast)
            {
                break;
            }
        }
    }

    FinalizeRepeatedSelfTestAggregateResult(aggregate, executionOrder, stoppedEarly);
    if (options.writeJsonSummary)
    {
        const std::filesystem::path jsonPath = SelfTest::GetSuiteArtifactPath(SelfTest::SelfTestSuite::CompareDirectories, L"results.json");
        SelfTest::WriteSuiteJson(aggregate, jsonPath);
    }

    if (outResult)
    {
        *outResult = aggregate;
    }

    return aggregate.failed == 0;
}

SelfTest::SelfTestOptions MakeFileOpsRunOptions(std::wstring_view runFilter, uint32_t repeatIndex)
{
    SelfTest::SelfTestOptions options     = g_selfTestOptions;
    options.caseFilter                    = std::wstring(runFilter);
    options.repeatCount                   = 1u;
    options.repeatIndex                   = repeatIndex;
    options.classifierProofSuiteContext   = SelfTest::ShouldUseExplicitCaseExecutionOrder(g_selfTestOptions);
    options.classifierProofShuffleContext = g_selfTestOptions.shuffleSeed.has_value();
    options.shuffleSeed.reset();
    return options;
}

void StartNextFileOpsSelfTestRun(HWND hWnd) noexcept
{
    if (g_fileOpsSelfTestRunIndex >= g_fileOpsSelfTestRunFilters.size())
    {
        return;
    }

    const std::wstring& runFilter = g_fileOpsSelfTestRunFilters[g_fileOpsSelfTestRunIndex];
    const uint32_t repeatIndex =
        g_fileOpsSelfTestRunIndex < g_fileOpsSelfTestRunRepeatIndexes.size() ? g_fileOpsSelfTestRunRepeatIndexes[g_fileOpsSelfTestRunIndex] : 1u;
    SelfTest::AppendSuiteTrace(
        SelfTest::SelfTestSuite::FileOperations,
        std::format(
            L"FileOpsSelfTest: family {}/{} repeat {} -> {}", g_fileOpsSelfTestRunIndex + 1, g_fileOpsSelfTestRunFilters.size(), repeatIndex, runFilter));
    SelfTest::AppendSelfTestTrace(std::format(
        L"FileOpsSelfTest: family {}/{} repeat {} -> {}", g_fileOpsSelfTestRunIndex + 1, g_fileOpsSelfTestRunFilters.size(), repeatIndex, runFilter));
    FileOperationsSelfTest::Start(hWnd, MakeFileOpsRunOptions(runFilter, repeatIndex));
    ++g_fileOpsSelfTestRunIndex;
}

void ResetSelfTestRunState() noexcept
{
    g_selfTestExitCode                = 0;
    g_selfTestRunFinalized            = false;
    g_selfTestRunStart                = std::chrono::steady_clock::now();
    g_selfTestRunResult               = {};
    g_selfTestRunResult.startedUtcIso = GetSelfTestUtcIso8601();
    SelfTest::SetRunStartedUtcIso(g_selfTestRunResult.startedUtcIso);
    g_selfTestRunResult.failFast     = g_selfTestOptions.failFast;
    g_selfTestRunResult.timeoutScale = g_selfTestOptions.timeoutScale;
    g_selfTestRunResult.caseFilter   = g_selfTestOptions.caseFilter;
    g_selfTestRunResult.repeatCount  = g_selfTestOptions.repeatCount;
    g_selfTestRunResult.shuffleSeed  = g_selfTestOptions.shuffleSeed;
    g_fileOpsSelfTestRunFilters.clear();
    g_fileOpsSelfTestRunRepeatIndexes.clear();
    g_fileOpsSelfTestExpectedCases.clear();
    g_fileOpsSelfTestRunIndex        = 0;
    g_fileOpsSelfTestAggregateResult = {};
    g_fileOpsSelfTestStartPending    = false;
}

void RecordSelfTestSuite(SelfTest::SelfTestSuiteResult result) noexcept
{
    g_selfTestRunResult.suites.push_back(std::move(result));
}

LRESULT RunCommandsSelfTestAndRequestShutdown(HWND hWnd) noexcept
{
    SplashScreen::IfExistSetText(L"Launching commands-selftest...");
    SelfTest::SelfTestSuiteResult commandsResult;
    Debug::Info(L"CommandsSelfTest: running");
    SelfTest::InitSelfTestRun(g_selfTestOptions);
    SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::Commands, L"CommandsSelfTest: begin");
    SelfTest::AppendSelfTestTrace(L"CommandsSelfTest: begin");
    SelfTest::AppendSelfTestTrace(L"CommandsSelfTest: calling CommandsSelfTest::Run");
    g_selfTestExitCode |= CommandsSelfTest::Run(hWnd, g_selfTestOptions, &commandsResult) ? 0 : 1;
    RecordSelfTestSuite(commandsResult);
    if (g_selfTestExitCode != 0)
    {
        SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::Commands, L"CommandsSelfTest: FAIL");
        SelfTest::AppendSelfTestTrace(L"CommandsSelfTest: FAIL");
        if (! commandsResult.failureMessage.empty())
        {
            SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::Commands, commandsResult.failureMessage);
            SelfTest::AppendSelfTestTrace(commandsResult.failureMessage);
        }
    }
    else
    {
        SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::Commands, L"CommandsSelfTest: PASS");
        SelfTest::AppendSelfTestTrace(L"CommandsSelfTest: PASS");
    }
    TraceSelfTestExitCode(L"CommandsSelfTest: end", g_selfTestExitCode);
    SplashScreen::CloseIfExist();
    if (PostMessageW(hWnd, WM_CLOSE, 0, 0) == 0)
    {
        FinalizeSelfTestRun();
        PostQuitMessage(g_selfTestExitCode);
    }
    return 0;
}
#endif

HMENU g_leftPaneMenu    = nullptr;
HMENU g_leftSortMenu    = nullptr;
HMENU g_leftDisplayMenu = nullptr;
HMENU g_leftGoToMenu    = nullptr;
HMENU g_leftShowMenu    = nullptr;

HMENU g_rightPaneMenu    = nullptr;
HMENU g_rightSortMenu    = nullptr;
HMENU g_rightDisplayMenu = nullptr;
HMENU g_rightGoToMenu    = nullptr;
HMENU g_rightShowMenu    = nullptr;

constexpr UINT kHistoryMenuMaxItems = 50u;

static void ResetMenuHandleCache() noexcept
{
    g_mainMenuHandle       = nullptr;
    g_filesMenu            = nullptr;
    g_viewMenu             = nullptr;
    g_editMenu             = nullptr;
    g_editAdvancedMenu     = nullptr;
    g_viewThemeMenu        = nullptr;
    g_viewPluginsMenu      = nullptr;
    g_viewWithMenu         = nullptr;
    g_editWithMenu         = nullptr;
    g_newTemplateMenu      = nullptr;
    g_userMenu             = nullptr;
    g_openFileExplorerMenu = nullptr;
    g_leftPaneMenu         = nullptr;
    g_leftSortMenu         = nullptr;
    g_leftDisplayMenu      = nullptr;
    g_leftGoToMenu         = nullptr;
    g_leftShowMenu         = nullptr;
    g_rightPaneMenu        = nullptr;
    g_rightSortMenu        = nullptr;
    g_rightDisplayMenu     = nullptr;
    g_rightGoToMenu        = nullptr;
    g_rightShowMenu        = nullptr;
    g_viewWithMenuIdToActionId.clear();
    g_editWithMenuIdToActionId.clear();
    g_newTemplateMenuIdToTemplateId.clear();
    g_userMenuIdToActionId.clear();
}

struct NavigatePathMenuTarget
{
    FolderWindow::Pane pane = FolderWindow::Pane::Left;
    std::filesystem::path path;
};

std::unordered_map<UINT, NavigatePathMenuTarget> g_navigatePathMenuTargets;

constexpr UINT kCustomThemeMenuIdFirst = 32800u;
constexpr UINT kCustomThemeMenuIdLast  = 32999u;

std::unordered_map<UINT, std::wstring> g_customThemeMenuIdToThemeId;
std::unordered_map<std::wstring, UINT> g_customThemeIdToMenuId;
std::vector<Common::Settings::ThemeDefinition> g_fileThemes;

constexpr UINT kPluginMenuIdFirst = 33500u;
constexpr UINT kPluginMenuIdLast  = 33699u;
std::unordered_map<UINT, std::wstring> g_pluginMenuIdToPluginId;
std::unordered_map<std::wstring, UINT> g_pluginIdToMenuId;

std::unordered_map<UINT, wil::unique_hbitmap> g_mainMenuIconBitmaps;

std::filesystem::path GetThemesDirectory()
{
    wil::unique_cotaskmem_string modulePath;
    const HRESULT hr = wil::GetModuleFileNameW<wil::unique_cotaskmem_string>(nullptr, modulePath);
    if (FAILED(hr) || ! modulePath)
    {
        return {};
    }
    return std::filesystem::path(modulePath.get()).parent_path() / L"Themes";
}

void CancelFunctionBarPressedKeyClearTimer(HWND hwnd) noexcept
{
    if (! hwnd)
    {
        return;
    }

    KillTimer(hwnd, kFunctionBarPressedKeyClearTimerId);
    g_functionBarPressedKeyClearPending = std::nullopt;
}

void SetFunctionBarPressedKeyState(std::optional<uint32_t> vk) noexcept
{
    g_functionBarPressedKey = vk;
    GetFolderWindow().SetFunctionBarPressedKey(vk);
}

void ScheduleFunctionBarPressedKeyClear(HWND hwnd, uint32_t vk) noexcept
{
    if (! hwnd)
    {
        return;
    }

    g_functionBarPressedKeyClearPending = vk;
    SetTimer(hwnd, kFunctionBarPressedKeyClearTimerId, kFunctionBarPressedKeyClearDelayMs, nullptr);
}

LRESULT OnMainWindowTimer(HWND hWnd, UINT_PTR timerId) noexcept
{
#ifdef ENABLE_TESTS
    if (timerId == kFileOpsSelfTestTimerId)
    {
        static std::atomic<bool> tickInProgress{false};
        if (tickInProgress.exchange(true, std::memory_order_acq_rel))
        {
            return 0;
        }
        const auto clearTickInProgress = wil::scope_exit([&] { tickInProgress.store(false, std::memory_order_release); });

        if (g_fileOpsSelfTestStartPending && ! FileOperationsSelfTest::IsRunning())
        {
            g_fileOpsSelfTestStartPending = false;
            StartNextFileOpsSelfTestRun(hWnd);
            return 0;
        }

        const bool done = FileOperationsSelfTest::Tick(hWnd);
        if (done)
        {
            const bool currentRunFailed                          = FileOperationsSelfTest::DidFail();
            const SelfTest::SelfTestSuiteResult currentRunResult = FileOperationsSelfTest::GetSuiteResult();
            const size_t completedRunIndex                       = g_fileOpsSelfTestRunIndex == 0u ? 0u : g_fileOpsSelfTestRunIndex - 1u;
            const uint32_t currentRepeatIndex =
                completedRunIndex < g_fileOpsSelfTestRunRepeatIndexes.size() ? g_fileOpsSelfTestRunRepeatIndexes[completedRunIndex] : 1u;
            MergeRepeatedSelfTestSuite(g_fileOpsSelfTestAggregateResult, SelfTest::SelfTestSuite::FileOperations, currentRunResult, currentRepeatIndex);
            g_selfTestExitCode |= currentRunFailed ? 1 : 0;

            const bool hasMoreRuns   = g_fileOpsSelfTestRunIndex < g_fileOpsSelfTestRunFilters.size();
            const bool cleanupFailed = std::ranges::any_of(currentRunResult.cases, [](const SelfTest::SelfTestCaseResult& result) noexcept {
                return result.name == L"Cleanup_RestorePluginConfig" && result.status == SelfTest::SelfTestCaseResult::Status::failed;
            });
            // A live worker can retain provider state and interlocks. Never seed another family on
            // top of a failed cleanup, even when ordinary assertion failures are not fail-fast.
            const bool stopEarly = cleanupFailed || FileOperationsSelfTest::HasRetainedFailureEvidence() || (currentRunFailed && g_selfTestOptions.failFast);
            if (hasMoreRuns && ! stopEarly)
            {
                g_fileOpsSelfTestStartPending = true;
                return 0;
            }

            KillTimer(hWnd, kFileOpsSelfTestTimerId);
            FinalizeRepeatedSelfTestAggregateResult(g_fileOpsSelfTestAggregateResult, g_fileOpsSelfTestExpectedCases, stopEarly);

            const bool fileOpsFailed = g_fileOpsSelfTestAggregateResult.failed != 0;
            g_selfTestExitCode |= fileOpsFailed ? 1 : 0;
            RecordSelfTestSuite(g_fileOpsSelfTestAggregateResult);
            if (SelfTest::GetSelfTestOptions().writeJsonSummary)
            {
                const std::filesystem::path jsonPath = SelfTest::GetSuiteArtifactPath(SelfTest::SelfTestSuite::FileOperations, L"results.json");
                SelfTest::WriteSuiteJson(g_fileOpsSelfTestAggregateResult, jsonPath);
            }

            if (fileOpsFailed)
            {
                SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::FileOperations, L"FileOpsSelfTest: FAIL");
                SelfTest::AppendSelfTestTrace(L"FileOpsSelfTest: FAIL");
                const std::wstring_view message = g_fileOpsSelfTestAggregateResult.failureMessage;
                if (! message.empty())
                {
                    SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::FileOperations, message);
                    SelfTest::AppendSelfTestTrace(message);
                }
            }
            else
            {
                SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::FileOperations, L"FileOpsSelfTest: PASS");
                SelfTest::AppendSelfTestTrace(L"FileOpsSelfTest: PASS");
            }
            TraceSelfTestExitCode(L"FileOpsSelfTest: end", g_selfTestExitCode);
            // Route file-operations self-test shutdown through WM_CLOSE/WM_DESTROY as well so
            // plugin managers, hot-reload, and window-owned resources tear down before process exit.
            SplashScreen::CloseIfExist();
            if (PostMessageW(hWnd, WM_CLOSE, 0, 0) == 0)
            {
                FinalizeSelfTestRun();
                PostQuitMessage(g_selfTestExitCode);
            }
        }
        return 0;
    }
#endif

    if (timerId != kFunctionBarPressedKeyClearTimerId)
    {
        return DefWindowProcW(hWnd, WM_TIMER, timerId, 0);
    }

    KillTimer(hWnd, kFunctionBarPressedKeyClearTimerId);

    if (g_functionBarPressedKeyClearPending.has_value() && g_functionBarPressedKey.has_value() &&
        g_functionBarPressedKey.value() == g_functionBarPressedKeyClearPending.value())
    {
        SetFunctionBarPressedKeyState(std::nullopt);
    }

    g_functionBarPressedKeyClearPending = std::nullopt;
    return 0;
}

FolderView::DisplayMode DisplayModeFromSettings(Common::Settings::FolderDisplayMode mode) noexcept
{
    switch (mode)
    {
        case Common::Settings::FolderDisplayMode::Brief: return FolderView::DisplayMode::Brief;
        case Common::Settings::FolderDisplayMode::Detailed: return FolderView::DisplayMode::Detailed;
        case Common::Settings::FolderDisplayMode::ExtraDetailed: return FolderView::DisplayMode::ExtraDetailed;
        case Common::Settings::FolderDisplayMode::Thumbnails: return FolderView::DisplayMode::Thumbnails;
    }
    return FolderView::DisplayMode::Brief;
}

FolderView::SortBy SortByFromSettings(Common::Settings::FolderSortBy sortBy) noexcept
{
    switch (sortBy)
    {
        case Common::Settings::FolderSortBy::Name: return FolderView::SortBy::Name;
        case Common::Settings::FolderSortBy::Extension: return FolderView::SortBy::Extension;
        case Common::Settings::FolderSortBy::Time: return FolderView::SortBy::Time;
        case Common::Settings::FolderSortBy::Size: return FolderView::SortBy::Size;
        case Common::Settings::FolderSortBy::Attributes: return FolderView::SortBy::Attributes;
        case Common::Settings::FolderSortBy::None: return FolderView::SortBy::None;
    }
    return FolderView::SortBy::Name;
}

FolderView::SortDirection SortDirectionFromSettings(Common::Settings::FolderSortDirection direction) noexcept
{
    switch (direction)
    {
        case Common::Settings::FolderSortDirection::Ascending: return FolderView::SortDirection::Ascending;
        case Common::Settings::FolderSortDirection::Descending: return FolderView::SortDirection::Descending;
    }
    return FolderView::SortDirection::Ascending;
}

Common::Settings::FolderDisplayMode DisplayModeToSettings(FolderView::DisplayMode mode) noexcept
{
    switch (mode)
    {
        case FolderView::DisplayMode::Brief: return Common::Settings::FolderDisplayMode::Brief;
        case FolderView::DisplayMode::Detailed: return Common::Settings::FolderDisplayMode::Detailed;
        case FolderView::DisplayMode::ExtraDetailed: return Common::Settings::FolderDisplayMode::ExtraDetailed;
        case FolderView::DisplayMode::Thumbnails: return Common::Settings::FolderDisplayMode::Thumbnails;
    }
    return Common::Settings::FolderDisplayMode::Brief;
}

Common::Settings::FolderSortBy SortByToSettings(FolderView::SortBy sortBy) noexcept
{
    switch (sortBy)
    {
        case FolderView::SortBy::Name: return Common::Settings::FolderSortBy::Name;
        case FolderView::SortBy::Extension: return Common::Settings::FolderSortBy::Extension;
        case FolderView::SortBy::Time: return Common::Settings::FolderSortBy::Time;
        case FolderView::SortBy::Size: return Common::Settings::FolderSortBy::Size;
        case FolderView::SortBy::Attributes: return Common::Settings::FolderSortBy::Attributes;
        case FolderView::SortBy::None: return Common::Settings::FolderSortBy::None;
    }
    return Common::Settings::FolderSortBy::Name;
}

Common::Settings::FolderSortDirection SortDirectionToSettings(FolderView::SortDirection direction) noexcept
{
    switch (direction)
    {
        case FolderView::SortDirection::Ascending: return Common::Settings::FolderSortDirection::Ascending;
        case FolderView::SortDirection::Descending: return Common::Settings::FolderSortDirection::Descending;
    }
    return Common::Settings::FolderSortDirection::Ascending;
}

std::wstring EscapeMenuLabel(std::wstring_view text)
{
    std::wstring result;
    result.reserve(text.size());

    for (wchar_t ch : text)
    {
        if (ch == L'\t')
        {
            result.push_back(L' ');
            continue;
        }

        result.push_back(ch);
        if (ch == L'&')
        {
            result.push_back(L'&');
        }
    }

    return result;
}

std::wstring ThemeIdFromThemeMode(ThemeMode mode)
{
    switch (mode)
    {
        case ThemeMode::Light: return L"builtin/light";
        case ThemeMode::Dark: return L"builtin/dark";
        case ThemeMode::Rainbow: return L"builtin/rainbow";
        case ThemeMode::HighContrast: return L"builtin/highContrast";
        case ThemeMode::System:
        default: return L"builtin/system";
    }
}

const Common::Settings::ThemeDefinition* FindThemeById(std::wstring_view id) noexcept;

void UpdateThemeModeFromCurrentSettings() noexcept
{
    std::wstring_view themeId = g_settings.theme.currentThemeId;
    if (themeId.rfind(L"user/", 0) == 0)
    {
        if (const auto* def = FindThemeById(themeId))
        {
            themeId = def->baseThemeId;
        }
    }

    g_themeMode = ThemeModeFromThemeId(themeId);
}

const Common::Settings::ThemeDefinition* FindThemeById(std::wstring_view id) noexcept
{
    for (const auto& def : g_settings.theme.themes)
    {
        if (def.id == id)
        {
            return &def;
        }
    }
    for (const auto& def : g_fileThemes)
    {
        if (def.id == id)
        {
            return &def;
        }
    }
    return nullptr;
}

struct CustomThemeGroups
{
    std::vector<const Common::Settings::ThemeDefinition*> fileThemes;
    std::vector<const Common::Settings::ThemeDefinition*> settingsThemes;
};

[[nodiscard]] CustomThemeGroups CollectCustomThemeGroups()
{
    CustomThemeGroups groups;

    std::unordered_map<std::wstring, const Common::Settings::ThemeDefinition*> settingsThemesById;
    settingsThemesById.reserve(g_settings.theme.themes.size());
    for (const auto& def : g_settings.theme.themes)
    {
        if (def.id.rfind(L"user/", 0) != 0)
        {
            continue;
        }
        settingsThemesById[def.id] = &def;
    }

    groups.settingsThemes.reserve(settingsThemesById.size());
    for (const auto& entry : settingsThemesById)
    {
        groups.settingsThemes.push_back(entry.second);
    }

    groups.fileThemes.reserve(g_fileThemes.size());
    for (const auto& def : g_fileThemes)
    {
        if (def.id.rfind(L"user/", 0) != 0)
        {
            continue;
        }
        if (settingsThemesById.contains(def.id))
        {
            continue;
        }
        groups.fileThemes.push_back(&def);
    }

    const auto byNameThenId = [](const Common::Settings::ThemeDefinition* a, const Common::Settings::ThemeDefinition* b)
    {
        if (a->name == b->name)
        {
            return a->id < b->id;
        }
        return a->name < b->name;
    };

    std::sort(groups.fileThemes.begin(), groups.fileThemes.end(), byNameThenId);
    std::sort(groups.settingsThemes.begin(), groups.settingsThemes.end(), byNameThenId);
    return groups;
}

bool IsConfiguredThemeResolvable(const Common::Settings::Settings& settings) noexcept
{
    const std::wstring_view themeId = settings.theme.currentThemeId;
    if (! themeId.starts_with(L"user/"))
        return true;
    const auto custom = std::find_if(settings.theme.themes.begin(),
                                     settings.theme.themes.end(),
                                     [&](const Common::Settings::ThemeDefinition& candidate) noexcept { return candidate.id == themeId; });
    if (custom == settings.theme.themes.end())
        return false;
    return ResolveAppThemeSelection(themeId, &*custom, L"RedSalamander").customDefinitionResolved;
}

AppTheme ResolveConfiguredTheme() noexcept
{
    std::wstring_view themeId = g_settings.theme.currentThemeId;

    const Common::Settings::ThemeDefinition* custom = nullptr;
    if (themeId.rfind(L"user/", 0) == 0)
    {
        custom = FindThemeById(themeId);
    }

    AppTheme theme = ResolveAppThemeSelection(themeId, custom, L"RedSalamander").theme;

    SettingsHotReload::ApplyUiPreferencesToTheme(g_settings, theme);

    return theme;
}

std::optional<std::filesystem::path> GetDefaultFolder() noexcept
{
    wil::unique_cotaskmem_string folderPath;
    if (SUCCEEDED(SHGetKnownFolderPath(FOLDERID_Documents, 0, nullptr, folderPath.put())) && folderPath)
    {
        return std::filesystem::path(folderPath.get());
    }
    return std::nullopt;
}

Localization::LanguagePreference GetLanguagePreferenceFromSettings(const Common::Settings::Settings& settings)
{
    Localization::LanguagePreference preference;
    if (! settings.ui || settings.ui->language.empty() || settings.ui->language == L"system")
    {
        preference.kind = Localization::LanguagePreferenceKind::System;
        return preference;
    }

    preference.kind    = Localization::LanguagePreferenceKind::Culture;
    preference.culture = settings.ui->language;
    return preference;
}

void CaptureRuntimeSettings(Common::Settings::Settings& settings, HWND hWnd) noexcept
{
    if (hWnd)
    {
        WindowPlacementPersistence::Save(settings, kMainWindowId, hWnd);
    }

    if (const HWND prefs = GetPreferencesDialogHandle())
    {
        WindowPlacementPersistence::Save(settings, kPreferencesWindowId, prefs);
    }

    if (const HWND connections = GetConnectionManagerDialogHandle())
    {
        WindowPlacementPersistence::Save(settings, kConnectionManagerWindowId, connections);
    }

    if (const HWND shortcuts = GetShortcutsWindowHandle())
    {
        WindowPlacementPersistence::Save(settings, kShortcutsWindowId, shortcuts);
    }

    if (const HWND findFiles = GetFindFilesWindowHandle())
    {
        WindowPlacementPersistence::Save(settings, kFindFilesWindowId, findFiles);
    }

    const auto captureItemPropertiesIfMatch = [&](HWND hwnd) noexcept
    {
        if (! hwnd)
        {
            return false;
        }

        wchar_t className[128]{};
        const int len = GetClassNameW(hwnd, className, static_cast<int>(std::size(className)));
        if (len <= 0)
        {
            return false;
        }

        if (wcscmp(className, kItemPropertiesWindowClassName) != 0)
        {
            return false;
        }

        WindowPlacementPersistence::Save(settings, kItemPropertiesWindowId, hwnd);
        return true;
    };

    if (! captureItemPropertiesIfMatch(GetForegroundWindow()))
    {
        if (const HWND props = FindWindowW(kItemPropertiesWindowClassName, nullptr))
        {
            WindowPlacementPersistence::Save(settings, kItemPropertiesWindowId, props);
        }
    }

    if (g_hFolderWindow.load(std::memory_order_acquire))
    {
        std::vector<Common::Settings::FolderHistoryFilterState> historyFilters;
        if (settings.folders.has_value())
        {
            historyFilters = settings.folders->historyFilters;
        }

        Common::Settings::FoldersSettings folders;
        const FolderWindow::Pane activePane = GetFolderWindow().GetFocusedPane();
        folders.active                      = activePane == FolderWindow::Pane::Right ? kRightPaneSlot : kLeftPaneSlot;
        folders.layout.splitRatio           = GetFolderWindow().GetSplitRatio();
        folders.showHiddenFiles             = GetFolderWindow().GetShowHiddenFiles();
        folders.showSystemFiles             = GetFolderWindow().GetShowSystemFiles();
        if (const std::optional<FolderWindow::Pane> zoomedPane = GetFolderWindow().GetZoomedPane())
        {
            folders.layout.zoomedPane            = zoomedPane.value() == FolderWindow::Pane::Left ? kLeftPaneSlot : kRightPaneSlot;
            folders.layout.zoomRestoreSplitRatio = GetFolderWindow().GetZoomRestoreSplitRatio();
        }

        const std::filesystem::path safeDefault = GetDefaultFolder().value_or(std::filesystem::path(L"C:\\"));

        auto addPane = [&](FolderWindow::Pane paneId, std::wstring_view slot)
        {
            Common::Settings::FolderPane pane;
            pane.slot = std::wstring(slot);

            std::filesystem::path current                         = safeDefault;
            const std::optional<std::filesystem::path> currentOpt = GetFolderWindow().GetCurrentPath(paneId);
            if (currentOpt.has_value() && ! currentOpt.value().empty())
            {
                current = currentOpt.value();
            }

            pane.current = current;

            pane.view.display               = DisplayModeToSettings(GetFolderWindow().GetDisplayMode(paneId));
            pane.view.sortBy                = SortByToSettings(GetFolderWindow().GetSortBy(paneId));
            pane.view.sortDirection         = SortDirectionToSettings(GetFolderWindow().GetSortDirection(paneId));
            pane.view.fileExtensionsVisible = GetFolderWindow().GetFileExtensionsVisible(paneId);
            pane.view.thumbnailSizeDip      = GetFolderWindow().GetThumbnailSizeDip(paneId);
            pane.view.thumbnailsVisible     = false;
            pane.view.navigationBarVisible  = GetFolderWindow().GetNavigationBarVisible(paneId);
            pane.view.filterBarVisible      = GetFolderWindow().GetFilterBarVisible(paneId);
            pane.view.statusBarVisible      = GetFolderWindow().GetStatusBarVisible(paneId);

            folders.items.push_back(std::move(pane));
        };

        addPane(FolderWindow::Pane::Left, kLeftPaneSlot);
        addPane(FolderWindow::Pane::Right, kRightPaneSlot);

        folders.historyMax = GetFolderWindow().GetFolderHistoryMax();
        folders.history    = GetFolderWindow().GetFolderHistory();

        if (! historyFilters.empty() && ! folders.history.empty())
        {
            folders.historyFilters.reserve(folders.history.size());
            for (const auto& historyPath : folders.history)
            {
                if (historyPath.empty())
                {
                    continue;
                }

                const std::wstring_view historyText = historyPath.native();
                const auto it =
                    std::find_if(historyFilters.begin(), historyFilters.end(), [&](const Common::Settings::FolderHistoryFilterState& state) noexcept {
                    return ! state.path.empty() && OrdinalString::EqualsNoCasePath(state.path, historyText);
                });
                if (it == historyFilters.end())
                {
                    continue;
                }

                if (! it->enabled && it->text.empty())
                {
                    continue;
                }

                Common::Settings::FolderHistoryFilterState state = *it;
                state.path                                       = historyPath;
                folders.historyFilters.push_back(std::move(state));
            }
        }

        settings.folders = std::move(folders);
    }

    Common::Settings::MainMenuState menuState;
    menuState.menuBarVisible     = g_menuBarVisible;
    menuState.functionBarVisible = g_functionBarVisible;
    settings.mainMenu            = menuState;
}

void CaptureRuntimeSettings(HWND hWnd) noexcept
{
    CaptureRuntimeSettings(g_settings, hWnd);
}

[[nodiscard]] HRESULT WriteSessionEndSettings(const Common::Settings::Settings& settings) noexcept
{
#ifdef ENABLE_TESTS
    SessionEndSettingsWriterForSelfTest writer = nullptr;
    {
        const std::scoped_lock lock(g_debugSessionEndSettingsMutex);
        writer = g_debugSessionEndSettingsWriter;
    }
    if (writer)
    {
        return writer(kAppId, settings);
    }
#endif

    constexpr DWORD kSessionEndSettingsSaveTimeoutMs = 5000u;
    return SettingsHotReload::SaveSettingsForSessionEnd(kAppId, settings, kSessionEndSettingsSaveTimeoutMs);
}

void CaptureAndSaveRuntimeSettingsForSessionEnd(HWND hWnd) noexcept
{
    RuntimeSettingsSaveOwner expected = RuntimeSettingsSaveOwner::None;
    if (! g_runtimeSettingsSaveOwner.compare_exchange_strong(
            expected, RuntimeSettingsSaveOwner::SessionEnd, std::memory_order_acq_rel, std::memory_order_acquire))
    {
        return;
    }

    const auto startedAt = std::chrono::steady_clock::now();
    CaptureRuntimeSettings(hWnd);
    const Common::Settings::Settings settingsToSave = SettingsSave::PrepareForSave(g_settings);
    const HRESULT saveHr                            = WriteSessionEndSettings(settingsToSave);
    const uint64_t durationUs                       = Debug::Perf::ElapsedUs(startedAt);
    Debug::Perf::Emit(L"App.Shutdown.SessionEndSettingsSave", L"confirmed-session-end", durationUs, 1u, 0u, saveHr);

#ifdef ENABLE_TESTS
    {
        const std::scoped_lock lock(g_debugSessionEndSettingsMutex);
        ++g_debugSessionEndSettingsSnapshot.writerCallCount;
        g_debugSessionEndSettingsSnapshot.durationUs = durationUs;
        g_debugSessionEndSettingsSnapshot.lastResult = saveHr;
        g_debugSessionEndSettingsSnapshot.settings   = settingsToSave;
    }
#endif

    if (FAILED(saveHr))
    {
        const std::filesystem::path settingsPath = Common::Settings::GetSettingsPath(kAppId);
        DBGOUT_ERROR(L"Session-end SaveSettings failed (hr=0x{:08X}) path={}\n", static_cast<unsigned long>(saveHr), settingsPath.wstring());
    }
}

void SaveAppSettings(HWND hWnd) noexcept
{
    constexpr DWORD kFinalSettingsSaveTimeoutMs = 5000u;
    RuntimeSettingsSaveOwner expected           = RuntimeSettingsSaveOwner::None;
    const bool saveSettings                     = g_runtimeSettingsSaveOwner.compare_exchange_strong(
        expected, RuntimeSettingsSaveOwner::NormalShutdown, std::memory_order_acq_rel, std::memory_order_acquire);
    if (saveSettings)
    {
        PrepareFloatingTerminalWindowForAppShutdown();
        CaptureRuntimeSettings(hWnd);
    }

#ifdef ENABLE_TESTS
    {
        const std::scoped_lock lock(g_debugSessionEndSettingsMutex);
        ++g_debugSessionEndSettingsSnapshot.normalTeardownCallCount;
    }
#endif
    if (const HWND floatingTerminal = GetFloatingTerminalWindowHandle())
    {
        SendMessageW(floatingTerminal, WM_CLOSE, 0u, 0);
    }
    GetFolderWindow().CloseAllViewers();
    const auto pluginSchemas = CollectPluginConfigurationSchemas(g_settings);
    if (g_hFolderWindow.exchange(nullptr, std::memory_order_acq_rel))
    {
        GetFolderWindow().Destroy();
    }
    FileSystemPluginManager::GetInstance().Shutdown(g_settings);
    ViewerPluginManager::GetInstance().Shutdown(g_settings);

    if (! saveSettings)
    {
        return;
    }

    const HRESULT saveHr = SettingsHotReload::SaveSettingsAndSchemaForProcessShutdown(kAppId, g_settings, pluginSchemas, kFinalSettingsSaveTimeoutMs);
#ifdef ENABLE_TESTS
    if (OwnedShutdownSelfTest::UsesProductionRoute(hWnd))
        OwnedShutdownSelfTest::RecordNormalSettingsSave(saveSettings, saveHr);
#endif
    if (SUCCEEDED(saveHr))
    {
        return;
    }

    const std::filesystem::path settingsPath = Common::Settings::GetSettingsPath(kAppId);
    DBGOUT_ERROR(L"SaveSettings failed (hr=0x{:08X}) path={}\n", static_cast<unsigned long>(saveHr), settingsPath.wstring());
}

void UpdateThemeMenuChecks() noexcept
{
    if (! g_viewThemeMenu)
    {
        return;
    }

    const bool highContrastEnabled = IsHighContrastEnabled();

    EnableMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_HIGH_CONTRAST, MF_BYCOMMAND | MF_GRAYED);
    CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_HIGH_CONTRAST, static_cast<UINT>(MF_BYCOMMAND | (highContrastEnabled ? MF_CHECKED : MF_UNCHECKED)));

    for (const auto& [id, _] : g_customThemeMenuIdToThemeId)
    {
        CheckMenuItem(g_viewThemeMenu, id, MF_BYCOMMAND | MF_UNCHECKED);
    }

    const std::wstring currentThemeId = g_settings.theme.currentThemeId;
    const auto customIt               = g_customThemeIdToMenuId.find(currentThemeId);
    if (customIt != g_customThemeIdToMenuId.end())
    {
        CheckMenuItem(g_viewThemeMenu, customIt->second, MF_BYCOMMAND | MF_CHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_SYSTEM, MF_BYCOMMAND | MF_UNCHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_LIGHT, MF_BYCOMMAND | MF_UNCHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_DARK, MF_BYCOMMAND | MF_UNCHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_RAINBOW, MF_BYCOMMAND | MF_UNCHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_HIGH_CONTRAST_APP, MF_BYCOMMAND | MF_UNCHECKED);
        return;
    }

    const ThemeMode mode = ThemeModeFromThemeId(currentThemeId);
    if (mode == ThemeMode::HighContrast)
    {
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_SYSTEM, MF_BYCOMMAND | MF_UNCHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_LIGHT, MF_BYCOMMAND | MF_UNCHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_DARK, MF_BYCOMMAND | MF_UNCHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_RAINBOW, MF_BYCOMMAND | MF_UNCHECKED);
        CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_HIGH_CONTRAST_APP, MF_BYCOMMAND | MF_CHECKED);
        return;
    }

    CheckMenuItem(g_viewThemeMenu, IDM_VIEW_THEME_HIGH_CONTRAST_APP, MF_BYCOMMAND | MF_UNCHECKED);
    UINT checkedId = IDM_VIEW_THEME_SYSTEM;
    switch (mode)
    {
        case ThemeMode::System: checkedId = IDM_VIEW_THEME_SYSTEM; break;
        case ThemeMode::Light: checkedId = IDM_VIEW_THEME_LIGHT; break;
        case ThemeMode::Dark: checkedId = IDM_VIEW_THEME_DARK; break;
        case ThemeMode::Rainbow: checkedId = IDM_VIEW_THEME_RAINBOW; break;
        case ThemeMode::HighContrast: break;
    }

    CheckMenuRadioItem(g_viewThemeMenu, IDM_VIEW_THEME_SYSTEM, IDM_VIEW_THEME_RAINBOW, checkedId, MF_BYCOMMAND);
}

void UpdatePluginsMenuChecks() noexcept
{
    if (! g_viewPluginsMenu)
    {
        return;
    }

    const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
    std::wstring activeId(GetFolderWindow().GetFileSystemPluginId(pane));
    if (activeId.empty())
    {
        activeId = std::wstring(FileSystemPluginManager::GetInstance().GetActivePluginId());
    }

    for (const auto& [id, _] : g_pluginMenuIdToPluginId)
    {
        CheckMenuItem(g_viewPluginsMenu, id, MF_BYCOMMAND | MF_UNCHECKED);
    }

    const auto it = g_pluginIdToMenuId.find(activeId);
    if (it != g_pluginIdToMenuId.end())
    {
        CheckMenuItem(g_viewPluginsMenu, it->second, MF_BYCOMMAND | MF_CHECKED);
    }
}

static bool TryFindMenuPathToCommand(HMENU menu, UINT commandId, std::vector<HMENU>& path) noexcept
{
    if (! menu)
    {
        return false;
    }

    const int count = GetMenuItemCount(menu);
    if (count < 0)
    {
        return false;
    }

    path.push_back(menu);

    for (int pos = 0; pos < count; ++pos)
    {
        const UINT id = GetMenuItemID(menu, pos);
        if (id == commandId)
        {
            return true;
        }

        HMENU subMenu = GetSubMenu(menu, pos);
        if (! subMenu)
        {
            continue;
        }

        if (TryFindMenuPathToCommand(subMenu, commandId, path))
        {
            return true;
        }
    }

    path.pop_back();
    return false;
}

static size_t CommonPrefixSize(const std::vector<HMENU>& a, const std::vector<HMENU>& b) noexcept
{
    size_t i = 0;
    while (i < a.size() && i < b.size() && a[i] == b[i])
    {
        ++i;
    }
    return i;
}

static int FindMenuItemPosById(HMENU menu, UINT id) noexcept
{
    if (! menu)
    {
        return -1;
    }

    const int count = GetMenuItemCount(menu);
    if (count < 0)
    {
        return -1;
    }

    for (int pos = 0; pos < count; ++pos)
    {
        if (GetMenuItemID(menu, pos) == id)
        {
            return pos;
        }
    }

    return -1;
}

static HMENU FindSubMenuAfterCommand(HMENU menu, UINT commandId) noexcept
{
    if (! menu)
    {
        return nullptr;
    }

    const int commandPos = FindMenuItemPosById(menu, commandId);
    if (commandPos < 0)
    {
        return nullptr;
    }

    const int count = GetMenuItemCount(menu);
    if (count <= commandPos + 1)
    {
        return nullptr;
    }

    return GetSubMenu(menu, commandPos + 1);
}

static void DeleteMenuItemsFromPosition(HMENU menu, int startPos) noexcept
{
    if (! menu)
    {
        return;
    }

    const int count = GetMenuItemCount(menu);
    if (count < 0)
    {
        return;
    }

    for (int pos = count - 1; pos >= startPos; --pos)
    {
        DeleteMenu(menu, static_cast<UINT>(pos), MF_BYPOSITION);
    }
}

static bool IsOverlaySampleEnabled() noexcept
{
#if defined(_DEBUG) || defined(DEBUG)
    return true;
#else
    return false;
#endif
}

static bool IsMenuSeparatorAt(HMENU menu, int pos) noexcept
{
    if (! menu || pos < 0)
    {
        return false;
    }

    MENUITEMINFOW mii{};
    mii.cbSize = sizeof(mii);
    mii.fMask  = MIIM_FTYPE;
    if (! GetMenuItemInfoW(menu, static_cast<UINT>(pos), TRUE, &mii))
    {
        return false;
    }

    return (mii.fType & MFT_SEPARATOR) != 0;
}

static bool MenuContainsCommandIdRecursive(HMENU menu, UINT commandId) noexcept
{
    if (! menu)
    {
        return false;
    }

    if (FindMenuItemPosById(menu, commandId) >= 0)
    {
        return true;
    }

    const int count = GetMenuItemCount(menu);
    if (count <= 0)
    {
        return false;
    }

    for (int pos = 0; pos < count; ++pos)
    {
        HMENU subMenu = GetSubMenu(menu, pos);
        if (! subMenu)
        {
            continue;
        }

        if (MenuContainsCommandIdRecursive(subMenu, commandId))
        {
            return true;
        }
    }

    return false;
}

[[nodiscard]] static wchar_t GetMainMenuCommandIconGlyph(UINT menuCommandId) noexcept
{
    switch (menuCommandId)
    {
        case IDM_FILE_PREFERENCES: return FluentIcons::kSettings;
        case IDM_APP_COMPARE: return FluentIcons::kSyncFolder;
        case IDM_VIEW_PLUGINS_MANAGE: return FluentIcons::kPuzzle;
        case IDM_PANE_EXECUTE_OPEN: return FluentIcons::kOpenFile;
        case IDM_PANE_CONNECTION_MANAGER: return FluentIcons::kConnections;
        case IDM_PANE_CLIPBOARD_CUT: return FluentIcons::kCut;
        case IDM_PANE_CLIPBOARD_COPY: return FluentIcons::kCopy;
        case IDM_PANE_CLIPBOARD_PASTE: return FluentIcons::kPaste;
        case IDM_PANE_RENAME: return FluentIcons::kRename;
        case IDM_PANE_BATCH_RENAME: return FluentIcons::kRename;
        case IDM_PANE_DELETE: return FluentIcons::kDelete;
        case IDM_PANE_OPEN_PROPERTIES: return FluentIcons::kInfo;
        case IDM_PANE_CONNECT: return FluentIcons::kMapDrive;
        case IDM_PANE_SHOW_FOLDERS_HISTORY: return FluentIcons::kHistory;
        case IDM_PANE_FIND: return FluentIcons::kFind;
        case IDM_PANE_OPEN_COMMAND_SHELL: return FluentIcons::kCommandPrompt;
        case IDM_LEFT_TERMINAL_PANE: return FluentIcons::kCommandPrompt;
        case IDM_RIGHT_TERMINAL_PANE: return FluentIcons::kCommandPrompt;
        case IDM_TERMINAL_OPEN_FLOATING_WINDOW: return FluentIcons::kOpenFile;
        case IDM_APP_COMMAND_PALETTE: return FluentIcons::kCommandPrompt;
    }

    return 0;
}

static void RemoveOverlaySampleSubmenu(HMENU paneMenu, UINT sampleErrorCommandId) noexcept
{
    if (! paneMenu)
    {
        return;
    }

    const int itemCount = GetMenuItemCount(paneMenu);
    if (itemCount <= 0)
    {
        return;
    }

    for (int pos = 0; pos < itemCount; ++pos)
    {
        HMENU subMenu = GetSubMenu(paneMenu, pos);
        if (! subMenu)
        {
            continue;
        }

        if (! MenuContainsCommandIdRecursive(subMenu, sampleErrorCommandId))
        {
            continue;
        }

        DeleteMenu(paneMenu, static_cast<UINT>(pos), MF_BYPOSITION);
        if (pos > 0 && IsMenuSeparatorAt(paneMenu, pos - 1))
        {
            DeleteMenu(paneMenu, static_cast<UINT>(pos - 1), MF_BYPOSITION);
        }
        break;
    }
}

static void EnsurePaneMenuHandlesFor(
    HMENU mainMenu, UINT sortCommand, UINT displayCommand, HMENU& outPane, HMENU& outSort, HMENU& outDisplay, HMENU& outHistory) noexcept
{
    std::vector<HMENU> sortPath;
    std::vector<HMENU> displayPath;
    if (! TryFindMenuPathToCommand(mainMenu, sortCommand, sortPath) || ! TryFindMenuPathToCommand(mainMenu, displayCommand, displayPath))
    {
        return;
    }

    const size_t common = CommonPrefixSize(sortPath, displayPath);
    if (common < 2)
    {
        return;
    }

    HMENU paneMenu = sortPath[common - 1];
    outSort        = sortPath.back();
    outDisplay     = displayPath.back();
    outPane        = paneMenu;

    HMENU historyMenu   = nullptr;
    const int paneCount = GetMenuItemCount(paneMenu);
    for (int pos = 0; pos < paneCount; ++pos)
    {
        HMENU subMenu = GetSubMenu(paneMenu, pos);
        if (! subMenu)
        {
            continue;
        }

        if (subMenu == outSort || subMenu == outDisplay)
        {
            continue;
        }

        historyMenu = subMenu;
        break;
    }

    outHistory = historyMenu;
}

static void EnsureMenuHandles(HWND hWnd) noexcept
{
    HMENU mainMenu = GetMenu(hWnd);
    if (! mainMenu)
    {
        mainMenu = g_mainMenuHandle;
    }
    if (! mainMenu)
    {
        return;
    }

    if (! g_mainMenuHandle)
    {
        g_mainMenuHandle = mainMenu;
    }

    if (! g_filesMenu)
    {
        std::vector<HMENU> filesPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_PANE_VIEW, filesPath) && ! filesPath.empty())
        {
            g_filesMenu = filesPath.back();
        }
    }

    if (! g_viewMenu)
    {
        std::vector<HMENU> viewPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_VIEW_MENUBAR, viewPath) && ! viewPath.empty())
        {
            g_viewMenu = viewPath.back();
        }
    }

    if (! g_editMenu)
    {
        std::vector<HMENU> editPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_PANE_CLIPBOARD_COPY, editPath) && ! editPath.empty())
        {
            g_editMenu = editPath.back();
        }
    }

    if (! g_editAdvancedMenu)
    {
        std::vector<HMENU> advancedPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_PANE_SAVE_SELECTION, advancedPath) && ! advancedPath.empty())
        {
            g_editAdvancedMenu = advancedPath.back();
        }
    }

    if (! g_viewThemeMenu)
    {
        std::vector<HMENU> themePath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_VIEW_THEME_SYSTEM, themePath) && ! themePath.empty())
        {
            g_viewThemeMenu = themePath.back();
        }
    }

    if (! g_viewPluginsMenu)
    {
        std::vector<HMENU> pluginsPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_VIEW_PLUGINS_MANAGE, pluginsPath) && ! pluginsPath.empty())
        {
            g_viewPluginsMenu = pluginsPath.back();
        }
    }

    if (g_filesMenu)
    {
        if (! g_viewWithMenu)
        {
            g_viewWithMenu = FindSubMenuAfterCommand(g_filesMenu, IDM_PANE_ALTERNATE_VIEW);
        }

        if (! g_editWithMenu)
        {
            g_editWithMenu = FindSubMenuAfterCommand(g_filesMenu, IDM_PANE_ALTERNATE_EDIT);
        }

        if (! g_newTemplateMenu)
        {
            std::vector<HMENU> newTemplatePath;
            if (TryFindMenuPathToCommand(g_filesMenu, IDM_PANE_NEW_TEMPLATE_BASE, newTemplatePath) && ! newTemplatePath.empty())
            {
                g_newTemplateMenu = newTemplatePath.back();
            }
        }
    }

    if (! g_userMenu)
    {
        std::vector<HMENU> userMenuPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_PANE_USER_MENU_BASE, userMenuPath) && ! userMenuPath.empty())
        {
            g_userMenu = userMenuPath.back();
        }
    }

    if (! g_openFileExplorerMenu)
    {
        std::vector<HMENU> explorerPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_PANE_OPEN_CURRENT_FOLDER, explorerPath) && ! explorerPath.empty())
        {
            g_openFileExplorerMenu = explorerPath.back();
        }
    }

    if (! g_leftPaneMenu || ! g_leftSortMenu || ! g_leftDisplayMenu || ! g_leftGoToMenu)
    {
        EnsurePaneMenuHandlesFor(mainMenu, IDM_LEFT_SORT_NAME, IDM_LEFT_DISPLAY_BRIEF, g_leftPaneMenu, g_leftSortMenu, g_leftDisplayMenu, g_leftGoToMenu);
    }
    if (! g_leftShowMenu)
    {
        std::vector<HMENU> showPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_LEFT_SHOW_HIDDEN_FILES, showPath) && ! showPath.empty())
        {
            g_leftShowMenu = showPath.back();
        }
    }

    if (! g_rightPaneMenu || ! g_rightSortMenu || ! g_rightDisplayMenu || ! g_rightGoToMenu)
    {
        EnsurePaneMenuHandlesFor(mainMenu, IDM_RIGHT_SORT_NAME, IDM_RIGHT_DISPLAY_BRIEF, g_rightPaneMenu, g_rightSortMenu, g_rightDisplayMenu, g_rightGoToMenu);
    }
    if (! g_rightShowMenu)
    {
        std::vector<HMENU> showPath;
        if (TryFindMenuPathToCommand(mainMenu, IDM_RIGHT_SHOW_HIDDEN_FILES, showPath) && ! showPath.empty())
        {
            g_rightShowMenu = showPath.back();
        }
    }

    if (! IsOverlaySampleEnabled())
    {
        RemoveOverlaySampleSubmenu(g_leftPaneMenu, IDM_LEFT_OVERLAY_SAMPLE_ERROR);
        RemoveOverlaySampleSubmenu(g_rightPaneMenu, IDM_RIGHT_OVERLAY_SAMPLE_ERROR);
    }
}

static void RebuildPluginsMenuDynamicItems(HWND hWnd)
{
    if (! g_viewPluginsMenu)
    {
        return;
    }

    const int managePos = FindMenuItemPosById(g_viewPluginsMenu, IDM_VIEW_PLUGINS_MANAGE);
    if (managePos < 0)
    {
        return;
    }

    DeleteMenuItemsFromPosition(g_viewPluginsMenu, managePos + 1);

    g_pluginMenuIdToPluginId.clear();
    g_pluginIdToMenuId.clear();

    if (! AppendMenuW(g_viewPluginsMenu, MF_SEPARATOR, 0, nullptr))
    {
        return;
    }

    const auto& plugins = FileSystemPluginManager::GetInstance().GetPlugins();

    std::vector<const FileSystemPluginManager::PluginEntry*> embedded;
    std::vector<const FileSystemPluginManager::PluginEntry*> optional;
    std::vector<const FileSystemPluginManager::PluginEntry*> custom;

    embedded.reserve(plugins.size());
    optional.reserve(plugins.size());
    custom.reserve(plugins.size());

    for (const auto& entry : plugins)
    {
        switch (entry.origin)
        {
            case FileSystemPluginManager::PluginOrigin::Embedded: embedded.push_back(&entry); break;
            case FileSystemPluginManager::PluginOrigin::Optional: optional.push_back(&entry); break;
            case FileSystemPluginManager::PluginOrigin::Custom: custom.push_back(&entry); break;
        }
    }

    const auto byNameThenId = [](const FileSystemPluginManager::PluginEntry* a, const FileSystemPluginManager::PluginEntry* b)
    {
        const std::wstring an = (a && ! a->name.empty()) ? a->name : (a ? a->path.filename().wstring() : std::wstring());
        const std::wstring bn = (b && ! b->name.empty()) ? b->name : (b ? b->path.filename().wstring() : std::wstring());

        const int cmp = _wcsicmp(an.c_str(), bn.c_str());
        if (cmp != 0)
        {
            return cmp < 0;
        }

        const std::wstring aid = a ? a->id : std::wstring();
        const std::wstring bid = b ? b->id : std::wstring();
        return aid < bid;
    };

    std::sort(embedded.begin(), embedded.end(), byNameThenId);
    std::sort(optional.begin(), optional.end(), byNameThenId);
    std::sort(custom.begin(), custom.end(), byNameThenId);

    const std::wstring disabledSuffix    = LoadStringResource(nullptr, IDS_PLUGIN_SUFFIX_DISABLED);
    const std::wstring unavailableSuffix = LoadStringResource(nullptr, IDS_PLUGIN_SUFFIX_UNAVAILABLE);

    UINT nextId   = kPluginMenuIdFirst;
    bool wroteAny = false;

    const auto appendSection = [&](const std::vector<const FileSystemPluginManager::PluginEntry*>& items) -> bool
    {
        for (const auto* entry : items)
        {
            if (! entry)
            {
                continue;
            }

            if (nextId > kPluginMenuIdLast)
            {
                break;
            }

            std::wstring label = entry->name.empty() ? entry->path.filename().wstring() : entry->name;
            label              = EscapeMenuLabel(label);

            if (! entry->loadable && ! unavailableSuffix.empty())
            {
                label.append(L" ");
                label.append(unavailableSuffix);
            }
            else if (entry->disabled && ! disabledSuffix.empty())
            {
                label.append(L" ");
                label.append(disabledSuffix);
            }

            UINT flags = MF_STRING;
            if (entry->disabled || ! entry->loadable || entry->id.empty())
            {
                flags |= MF_GRAYED;
            }

            if (! AppendMenuW(g_viewPluginsMenu, flags, nextId, label.c_str()))
            {
                return false;
            }

            if (! entry->id.empty())
            {
                g_pluginMenuIdToPluginId[nextId] = entry->id;
                g_pluginIdToMenuId[entry->id]    = nextId;
            }

            ++nextId;
            wroteAny = true;
        }

        return true;
    };

    const auto appendSeparatorIf =
        [&](const std::vector<const FileSystemPluginManager::PluginEntry*>& current, const std::vector<const FileSystemPluginManager::PluginEntry*>& next)
    {
        if (current.empty() || next.empty())
        {
            return;
        }

        AppendMenuW(g_viewPluginsMenu, MF_SEPARATOR, 0, nullptr);
    };

    if (! appendSection(embedded))
    {
        return;
    }
    appendSeparatorIf(embedded, optional);
    if (! appendSection(optional))
    {
        return;
    }
    appendSeparatorIf(optional, custom);
    if (! appendSection(custom))
    {
        return;
    }

    if (! wroteAny)
    {
        const std::wstring emptyLabel = LoadStringResource(nullptr, IDS_MENU_EMPTY);
        AppendMenuW(g_viewPluginsMenu, MF_STRING | MF_GRAYED, 0, emptyLabel.empty() ? L"" : emptyLabel.c_str());
    }

    UpdatePluginsMenuChecks();
    DrawMenuBar(hWnd);
}

static void RebuildThemeMenuDynamicItems(HWND hWnd)
{
    if (! g_viewThemeMenu)
    {
        return;
    }

    const int lastBuiltInPos = FindMenuItemPosById(g_viewThemeMenu, IDM_VIEW_THEME_HIGH_CONTRAST_APP);
    if (lastBuiltInPos < 0)
    {
        return;
    }

    DeleteMenuItemsFromPosition(g_viewThemeMenu, lastBuiltInPos + 1);

    g_customThemeMenuIdToThemeId.clear();
    g_customThemeIdToMenuId.clear();

    const auto appendThemeNavigation = []() -> bool
    {
        if (! AppendMenuW(g_viewThemeMenu, MF_SEPARATOR, 0, nullptr))
        {
            return false;
        }

        std::wstring previousTheme = LoadStringResource(nullptr, IDS_CMD_THEME_SELECT_PREV);
        if (previousTheme.empty())
        {
            previousTheme = L"Previous Theme";
        }
        previousTheme = EscapeMenuLabel(previousTheme);
        if (! AppendMenuW(g_viewThemeMenu, MF_STRING, IDM_VIEW_THEME_PREV, previousTheme.c_str()))
        {
            return false;
        }

        std::wstring nextTheme = LoadStringResource(nullptr, IDS_CMD_THEME_SELECT_NEXT);
        if (nextTheme.empty())
        {
            nextTheme = L"Next Theme";
        }
        nextTheme = EscapeMenuLabel(nextTheme);
        return AppendMenuW(g_viewThemeMenu, MF_STRING, IDM_VIEW_THEME_NEXT, nextTheme.c_str()) != FALSE;
    };

    const CustomThemeGroups customThemes = CollectCustomThemeGroups();

    if (! customThemes.fileThemes.empty() || ! customThemes.settingsThemes.empty())
    {
        if (! AppendMenuW(g_viewThemeMenu, MF_SEPARATOR, 0, nullptr))
        {
            return;
        }

        UINT nextId = kCustomThemeMenuIdFirst;

        const auto addThemes = [&](const std::vector<const Common::Settings::ThemeDefinition*>& themes)
        {
            for (const auto* def : themes)
            {
                if (nextId > kCustomThemeMenuIdLast)
                {
                    break;
                }

                std::wstring label = def->name.empty() ? def->id : def->name;
                label              = EscapeMenuLabel(label);

                if (! AppendMenuW(g_viewThemeMenu, MF_STRING, nextId, label.c_str()))
                {
                    return false;
                }

                g_customThemeMenuIdToThemeId[nextId] = def->id;
                g_customThemeIdToMenuId[def->id]     = nextId;
                ++nextId;
            }

            return true;
        };

        if (! addThemes(customThemes.fileThemes))
        {
            return;
        }

        if (! customThemes.fileThemes.empty() && ! customThemes.settingsThemes.empty() && nextId <= kCustomThemeMenuIdLast)
        {
            if (! AppendMenuW(g_viewThemeMenu, MF_SEPARATOR, 0, nullptr))
            {
                return;
            }
        }

        if (! addThemes(customThemes.settingsThemes))
        {
            return;
        }
    }

    if (! appendThemeNavigation())
    {
        return;
    }

    DrawMenuBar(hWnd);
}

void UpdatePaneMenuChecks() noexcept
{
    auto updateSortDisplay = [](FolderWindow::Pane pane, HMENU sortMenu, HMENU displayMenu, UINT sortBase, UINT displayBase)
    {
        const FolderView::SortBy sortBy = GetFolderWindow().GetSortBy(pane);
        const UINT sortLast             = sortBase + static_cast<UINT>(FolderView::SortBy::None);
        const UINT sortChecked          = sortBase + static_cast<UINT>(sortBy);
        CheckMenuRadioItem(sortMenu, sortBase, sortLast, sortChecked, MF_BYCOMMAND);

        const FolderView::DisplayMode display = GetFolderWindow().GetDisplayMode(pane);
        const UINT displayChecked             = displayBase + static_cast<UINT>(display);
        CheckMenuRadioItem(displayMenu, displayBase, displayBase + 3, displayChecked, MF_BYCOMMAND);
    };

    if (g_leftSortMenu && g_leftDisplayMenu)
    {
        updateSortDisplay(FolderWindow::Pane::Left, g_leftSortMenu, g_leftDisplayMenu, IDM_LEFT_SORT_NAME, IDM_LEFT_DISPLAY_BRIEF);
    }
    if (g_rightSortMenu && g_rightDisplayMenu)
    {
        updateSortDisplay(FolderWindow::Pane::Right, g_rightSortMenu, g_rightDisplayMenu, IDM_RIGHT_SORT_NAME, IDM_RIGHT_DISPLAY_BRIEF);
    }

    if (g_leftGoToMenu)
    {
        const UINT backFlags = static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().CanHistoryBack(FolderWindow::Pane::Left) ? MF_ENABLED : MF_GRAYED));
        EnableMenuItem(g_leftGoToMenu, IDM_LEFT_GO_TO_BACK, backFlags);

        const UINT forwardFlags = static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().CanHistoryForward(FolderWindow::Pane::Left) ? MF_ENABLED : MF_GRAYED));
        EnableMenuItem(g_leftGoToMenu, IDM_LEFT_GO_TO_FORWARD, forwardFlags);
    }

    if (g_rightGoToMenu)
    {
        const UINT backFlags = static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().CanHistoryBack(FolderWindow::Pane::Right) ? MF_ENABLED : MF_GRAYED));
        EnableMenuItem(g_rightGoToMenu, IDM_RIGHT_GO_TO_BACK, backFlags);

        const UINT forwardFlags = static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().CanHistoryForward(FolderWindow::Pane::Right) ? MF_ENABLED : MF_GRAYED));
        EnableMenuItem(g_rightGoToMenu, IDM_RIGHT_GO_TO_FORWARD, forwardFlags);
    }

    const UINT leftStatusCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetStatusBarVisible(FolderWindow::Pane::Left) ? MF_CHECKED : MF_UNCHECKED));
    const UINT rightStatusCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetStatusBarVisible(FolderWindow::Pane::Right) ? MF_CHECKED : MF_UNCHECKED));
    const UINT leftFileExtensionsCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetFileExtensionsVisible(FolderWindow::Pane::Left) ? MF_CHECKED : MF_UNCHECKED));
    const UINT rightFileExtensionsCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetFileExtensionsVisible(FolderWindow::Pane::Right) ? MF_CHECKED : MF_UNCHECKED));
    const UINT leftPreviewPaneCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().IsPreviewPaneOpenForSource(FolderWindow::Pane::Left) ? MF_CHECKED : MF_UNCHECKED));
    const UINT rightPreviewPaneCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().IsPreviewPaneOpenForSource(FolderWindow::Pane::Right) ? MF_CHECKED : MF_UNCHECKED));
    const UINT leftFilterBarCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetFilterBarVisible(FolderWindow::Pane::Left) ? MF_CHECKED : MF_UNCHECKED));
    const UINT rightFilterBarCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetFilterBarVisible(FolderWindow::Pane::Right) ? MF_CHECKED : MF_UNCHECKED));
    const UINT leftNavigationCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetNavigationBarVisible(FolderWindow::Pane::Left) ? MF_CHECKED : MF_UNCHECKED));
    const UINT rightNavigationCheck =
        static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetNavigationBarVisible(FolderWindow::Pane::Right) ? MF_CHECKED : MF_UNCHECKED));
    const UINT hiddenFilesCheck = static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetShowHiddenFiles() ? MF_CHECKED : MF_UNCHECKED));
    const UINT systemFilesCheck = static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().GetShowSystemFiles() ? MF_CHECKED : MF_UNCHECKED));

    if (g_leftPaneMenu)
    {
        CheckMenuItem(g_leftPaneMenu, IDM_LEFT_PREVIEW_PANE, leftPreviewPaneCheck);
    }

    if (g_rightPaneMenu)
    {
        CheckMenuItem(g_rightPaneMenu, IDM_RIGHT_PREVIEW_PANE, rightPreviewPaneCheck);
    }

    if (g_leftShowMenu)
    {
        CheckMenuItem(g_leftShowMenu, IDM_LEFT_SHOW_HIDDEN_FILES, hiddenFilesCheck);
        CheckMenuItem(g_leftShowMenu, IDM_LEFT_SHOW_SYSTEM_FILES, systemFilesCheck);
        CheckMenuItem(g_leftShowMenu, IDM_LEFT_SHOW_FILE_EXTENSIONS, leftFileExtensionsCheck);
        CheckMenuItem(g_leftShowMenu, IDM_LEFT_FILTER_BAR, leftFilterBarCheck);
        CheckMenuItem(g_leftShowMenu, IDM_LEFT_NAVIGATION_BAR, leftNavigationCheck);
        CheckMenuItem(g_leftShowMenu, IDM_LEFT_STATUSBAR, leftStatusCheck);
    }

    if (g_rightShowMenu)
    {
        CheckMenuItem(g_rightShowMenu, IDM_RIGHT_SHOW_HIDDEN_FILES, hiddenFilesCheck);
        CheckMenuItem(g_rightShowMenu, IDM_RIGHT_SHOW_SYSTEM_FILES, systemFilesCheck);
        CheckMenuItem(g_rightShowMenu, IDM_RIGHT_SHOW_FILE_EXTENSIONS, rightFileExtensionsCheck);
        CheckMenuItem(g_rightShowMenu, IDM_RIGHT_FILTER_BAR, rightFilterBarCheck);
        CheckMenuItem(g_rightShowMenu, IDM_RIGHT_NAVIGATION_BAR, rightNavigationCheck);
        CheckMenuItem(g_rightShowMenu, IDM_RIGHT_STATUSBAR, rightStatusCheck);
    }

    if (g_viewMenu)
    {
        const UINT menuBarCheck = static_cast<UINT>(MF_BYCOMMAND | (g_menuBarVisible ? MF_CHECKED : MF_UNCHECKED));
        CheckMenuItem(g_viewMenu, IDM_VIEW_MENUBAR, menuBarCheck);

        const UINT functionBarCheck = static_cast<UINT>(MF_BYCOMMAND | (g_functionBarVisible ? MF_CHECKED : MF_UNCHECKED));
        CheckMenuItem(g_viewMenu, IDM_VIEW_FUNCTIONBAR, functionBarCheck);

        const UINT issuesPaneCheck = static_cast<UINT>(MF_BYCOMMAND | (GetFolderWindow().IsFileOperationsIssuesPaneVisible() ? MF_CHECKED : MF_UNCHECKED));
        CheckMenuItem(g_viewMenu, IDM_VIEW_FILEOPS_FAILED_ITEMS, issuesPaneCheck);
    }

    if (g_editMenu)
    {
        const bool canRestore   = GetFolderWindow().HasSavedSelection();
        const UINT restoreFlags = static_cast<UINT>(MF_BYCOMMAND | (canRestore ? MF_ENABLED : MF_GRAYED));
        EnableMenuItem(g_editMenu, IDM_PANE_SELECTION_RESTORE, restoreFlags);
    }

    if (g_editAdvancedMenu)
    {
        const bool canRestore   = GetFolderWindow().HasSavedSelection();
        const UINT restoreFlags = static_cast<UINT>(MF_BYCOMMAND | (canRestore ? MF_ENABLED : MF_GRAYED));
        EnableMenuItem(g_editAdvancedMenu, IDM_PANE_SELECTION_RESTORE, restoreFlags);

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        const bool canShowHidden      = GetFolderWindow().CanShowHiddenNames(pane);
        const UINT showHiddenFlags    = static_cast<UINT>(MF_BYCOMMAND | (canShowHidden ? MF_ENABLED : MF_GRAYED));
        EnableMenuItem(g_editAdvancedMenu, IDM_PANE_SELECTION_SHOW_HIDDEN_NAMES, showHiddenFlags);
    }
}

[[nodiscard]] std::optional<std::wstring> TryGetDynamicMenuShortcutText(UINT menuCommandId) noexcept;

void ShowSortMenuPopup(HWND hWnd, FolderWindow::Pane pane, POINT screenPoint) noexcept
{
    const auto loadLabel = [](UINT stringId, std::wstring_view fallback) noexcept -> std::wstring
    {
        std::wstring text = LoadStringResource(nullptr, stringId);
        if (text.empty())
        {
            text.assign(fallback);
        }
        return text;
    };

    EnsureMenuHandles(hWnd);
    UpdatePaneMenuChecks();

    const bool isLeft            = pane == FolderWindow::Pane::Left;
    const UINT idName            = isLeft ? IDM_LEFT_SORT_NAME : IDM_RIGHT_SORT_NAME;
    const UINT idExt             = isLeft ? IDM_LEFT_SORT_EXTENSION : IDM_RIGHT_SORT_EXTENSION;
    const UINT idTime            = isLeft ? IDM_LEFT_SORT_TIME : IDM_RIGHT_SORT_TIME;
    const UINT idSize            = isLeft ? IDM_LEFT_SORT_SIZE : IDM_RIGHT_SORT_SIZE;
    const UINT idAttr            = isLeft ? IDM_LEFT_SORT_ATTRIBUTES : IDM_RIGHT_SORT_ATTRIBUTES;
    const UINT idNone            = isLeft ? IDM_LEFT_SORT_NONE : IDM_RIGHT_SORT_NONE;
    const UINT idThumbSmall      = isLeft ? IDM_LEFT_THUMBNAIL_SIZE_SMALL : IDM_RIGHT_THUMBNAIL_SIZE_SMALL;
    const UINT idThumbMedium     = isLeft ? IDM_LEFT_THUMBNAIL_SIZE_MEDIUM : IDM_RIGHT_THUMBNAIL_SIZE_MEDIUM;
    const UINT idThumbLarge      = isLeft ? IDM_LEFT_THUMBNAIL_SIZE_LARGE : IDM_RIGHT_THUMBNAIL_SIZE_LARGE;
    const UINT idThumbExtraLarge = isLeft ? IDM_LEFT_THUMBNAIL_SIZE_EXTRA_LARGE : IDM_RIGHT_THUMBNAIL_SIZE_EXTRA_LARGE;
    const std::array<UINT, Common::Settings::Thumbnail::StopsDip.size()> thumbnailCommandIds{
        idThumbSmall,
        idThumbMedium,
        idThumbLarge,
        idThumbExtraLarge,
    };
    const std::array<UINT, Common::Settings::Thumbnail::StopsDip.size()> thumbnailLabelIds{
        IDS_PREFS_PANES_THUMBNAIL_SIZE_SMALL,
        IDS_PREFS_PANES_THUMBNAIL_SIZE_MEDIUM,
        IDS_PREFS_PANES_THUMBNAIL_SIZE_LARGE,
        IDS_PREFS_PANES_THUMBNAIL_SIZE_EXTRA_LARGE,
    };
    const std::array<std::wstring_view, Common::Settings::Thumbnail::StopsDip.size()> thumbnailFallbackLabels{
        L"Small",
        L"Medium",
        L"Large",
        L"Extra Large",
    };

    UINT checkedId = idNone;
    switch (GetFolderWindow().GetSortBy(pane))
    {
        case FolderView::SortBy::Name: checkedId = idName; break;
        case FolderView::SortBy::Extension: checkedId = idExt; break;
        case FolderView::SortBy::Time: checkedId = idTime; break;
        case FolderView::SortBy::Size: checkedId = idSize; break;
        case FolderView::SortBy::Attributes: checkedId = idAttr; break;
        case FolderView::SortBy::None: checkedId = idNone; break;
    }

    auto makeRadioItem = [&](UINT commandId, UINT stringId, std::wstring_view fallback) noexcept
    {
        DxUi::MenuFlyoutItem item{};
        item.kind            = DxUi::MenuItemKind::Radio;
        item.text            = loadLabel(stringId, fallback);
        item.commandId       = static_cast<int>(commandId);
        item.checked         = commandId == checkedId;
        item.acceleratorText = TryGetDynamicMenuShortcutText(commandId).value_or(std::wstring{});
        return item;
    };

    const uint32_t thumbnailSizeDip = GetFolderWindow().GetThumbnailSizeDip(pane);

    std::vector<DxUi::MenuFlyoutItem> items;
    items.reserve(8u);
    items.push_back(makeRadioItem(idNone, IDS_PREFS_PANES_SORT_NONE, L"None"));
    items.push_back(makeRadioItem(idName, IDS_PREFS_PANES_SORT_NAME, L"Name"));
    items.push_back(makeRadioItem(idExt, IDS_PREFS_PANES_SORT_EXTENSION, L"Extension"));
    items.push_back(makeRadioItem(idTime, IDS_PREFS_PANES_SORT_TIME, L"Time"));
    items.push_back(makeRadioItem(idSize, IDS_PREFS_PANES_SORT_SIZE, L"Size"));
    items.push_back(makeRadioItem(idAttr, IDS_PREFS_PANES_SORT_ATTRIBUTES, L"Attributes"));

    DxUi::MenuFlyoutItem separator{};
    separator.kind = DxUi::MenuItemKind::Separator;
    items.push_back(std::move(separator));

    DxUi::MenuFlyoutItem thumbnailSlider{};
    thumbnailSlider.kind = DxUi::MenuItemKind::Slider;
    thumbnailSlider.text = loadLabel(IDS_PREFS_PANES_THUMBNAIL_SIZE, L"Thumbnail size");
    thumbnailSlider.sliderStops.reserve(Common::Settings::Thumbnail::StopsDip.size());
    for (size_t index = 0u; index < Common::Settings::Thumbnail::StopsDip.size(); ++index)
    {
        thumbnailSlider.sliderStops.push_back(DxUi::MenuFlyoutItem::SliderStop{
            .text      = loadLabel(thumbnailLabelIds[index], thumbnailFallbackLabels[index]),
            .commandId = static_cast<int>(thumbnailCommandIds[index]),
        });
    }
    thumbnailSlider.sliderValue = static_cast<uint32_t>(Common::Settings::Thumbnail::StopIndexForSizeDip(thumbnailSizeDip));
    thumbnailSlider.acceleratorText =
        thumbnailSlider.sliderValue < thumbnailSlider.sliderStops.size() ? thumbnailSlider.sliderStops[thumbnailSlider.sliderValue].text : std::wstring{};
    items.push_back(std::move(thumbnailSlider));

    DxUi::ContextMenuSessionCallbacks callbacks{};
    callbacks.rootHorizontalAlignment = DxUi::ContextMenuRootHorizontalAlignment::End;
    callbacks.rootVerticalPlacement   = DxUi::ContextMenuRootVerticalPlacement::Above;

    if (const auto result = DxUi::ContextMenu::Show(hWnd, screenPoint, items, MakeAppThemeDxPalette(ResolveConfiguredTheme()), callbacks); result.has_value())
    {
        PostMessageW(hWnd, WM_COMMAND, MAKEWPARAM(static_cast<WORD>(result.value()), 0), 0);
    }
}

void AppendEmptyMenuItem(HMENU menu) noexcept
{
    if (! menu)
    {
        return;
    }

    const std::wstring emptyLabel = LoadStringResource(nullptr, IDS_MENU_EMPTY);
    AppendMenuW(menu, MF_STRING | MF_GRAYED, 0, emptyLabel.empty() ? L"" : emptyLabel.c_str());
}

[[nodiscard]] std::wstring GetComputerNameText()
{
    wchar_t computerName[MAX_COMPUTERNAME_LENGTH + 1]{};
    DWORD computerNameLength = static_cast<DWORD>(std::size(computerName));
    if (GetComputerNameW(computerName, &computerNameLength) == FALSE || computerNameLength == 0u)
    {
        return {};
    }

    return std::wstring(computerName, computerNameLength);
}

[[nodiscard]] std::wstring GetFileActionMenuText(const Common::Settings::FileActionDefinition& action)
{
    if (! action.displayName.empty())
    {
        return action.displayName;
    }

    return action.id;
}

void RebuildFileActionMenuDynamicItems(HMENU menu, bool viewerActions)
{
    if (! menu)
    {
        return;
    }

    Debug::Perf::Scope perf(viewerActions ? L"fileaction.viewwith.menu_populate_us" : L"fileaction.editwith.menu_populate_us");

    DeleteMenuItemsFromPosition(menu, 0);
    auto& menuMap = viewerActions ? g_viewWithMenuIdToActionId : g_editWithMenuIdToActionId;
    menuMap.clear();

    const FolderWindow::Pane pane                          = GetFolderWindow().GetFocusedPane();
    const std::optional<std::filesystem::path> focusedPath = GetFolderWindow().GetFocusedItemPath(pane);
    if (! focusedPath.has_value())
    {
        AppendEmptyMenuItem(menu);
        perf.SetValue0(0u);
        perf.SetValue1(0u);
        return;
    }

    const std::vector<Common::Settings::FileActionDefinition>& actionSettings =
        viewerActions ? g_settings.fileActions.viewers.actions : g_settings.fileActions.editors.actions;
    const std::wstring computerName = GetComputerNameText();
    const std::vector<const Common::Settings::FileActionDefinition*> actions =
        FileActionResolver::CollectApplicableActions(actionSettings, focusedPath.value(), computerName);

    const UINT firstId = viewerActions ? IDM_PANE_VIEW_WITH_BASE : IDM_PANE_EDIT_WITH_BASE;
    const UINT lastId  = viewerActions ? IDM_PANE_VIEW_WITH_LAST : IDM_PANE_EDIT_WITH_LAST;
    UINT nextId        = firstId;
    uint64_t written   = 0;

    for (const Common::Settings::FileActionDefinition* action : actions)
    {
        if (! action || action->id.empty() || nextId > lastId)
        {
            continue;
        }

        const std::wstring text = GetFileActionMenuText(*action);
        if (text.empty())
        {
            continue;
        }

        if (AppendMenuW(menu, MF_STRING, nextId, text.c_str()) != FALSE)
        {
            menuMap.emplace(nextId, action->id);
            ++nextId;
            ++written;
        }
    }

    if (written == 0)
    {
        AppendEmptyMenuItem(menu);
    }

    perf.SetValue0(static_cast<uint64_t>(actions.size()));
    perf.SetValue1(written);
}

void RebuildUserMenuDynamicItems(HMENU menu)
{
    if (! menu)
    {
        return;
    }

    Debug::Perf::Scope perf(L"usermenu.menu_populate_us");

    DeleteMenuItemsFromPosition(menu, 0);
    g_userMenuIdToActionId.clear();

    const FolderWindow::Pane pane                       = GetFolderWindow().GetFocusedPane();
    const std::vector<FolderWindow::UserMenuItem> items = GetFolderWindow().CollectUserMenuItems(pane);

    UINT nextId      = IDM_PANE_USER_MENU_BASE;
    uint64_t written = 0;
    for (const FolderWindow::UserMenuItem& item : items)
    {
        if (item.id.empty() || item.displayName.empty() || nextId > IDM_PANE_USER_MENU_LAST)
        {
            continue;
        }

        const UINT flags = item.enabled ? MF_STRING : (MF_STRING | MF_GRAYED);
        if (AppendMenuW(menu, flags, nextId, item.displayName.c_str()) != FALSE)
        {
            g_userMenuIdToActionId.emplace(nextId, item.id);
            ++nextId;
            ++written;
        }
    }

    if (written == 0)
    {
        AppendEmptyMenuItem(menu);
    }

    perf.SetValue0(static_cast<uint64_t>(items.size()));
    perf.SetValue1(written);
}

[[nodiscard]] POINT GetUserMenuPopupAnchor(HWND ownerWindow) noexcept
{
    RECT rect{};
    if (const HWND focusedFolderView = GetFolderWindow().GetFocusedFolderViewHwnd(); focusedFolderView && GetWindowRect(focusedFolderView, &rect) != FALSE)
    {
        return POINT{rect.left + 8, rect.top + 8};
    }

    if (ownerWindow && GetWindowRect(ownerWindow, &rect) != FALSE)
    {
        return POINT{rect.left + 16, rect.top + GetSystemMetrics(SM_CYMENU) + 8};
    }

    return {};
}

void ShowUserMenuPopup(HWND hWnd) noexcept
{
    EnsureMenuHandles(hWnd);
    if (! g_userMenu)
    {
        return;
    }

    RebuildUserMenuDynamicItems(g_userMenu);

    const POINT point = GetUserMenuPopupAnchor(hWnd);
    Common::RequestForegroundWindow(hWnd);
    const UINT commandId =
        static_cast<UINT>(TrackPopupMenuEx(g_userMenu, TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RIGHTBUTTON | TPM_RETURNCMD, point.x, point.y, hWnd, nullptr));
    if (commandId != 0u)
    {
        SendMessageW(hWnd, WM_COMMAND, MAKEWPARAM(static_cast<WORD>(commandId), 0), 0);
    }
}

void RebuildShellNewTemplateMenuDynamicItems(HMENU menu, FolderWindow::Pane pane)
{
    if (! menu)
    {
        return;
    }

    Debug::Perf::Scope perf(L"shellnew.menu_populate_us");

    constexpr int kFirstDynamicPosition = 3;
    DeleteMenuItemsFromPosition(menu, kFirstDynamicPosition);
    g_newTemplateMenuIdToTemplateId.clear();

    const std::vector<FolderWindow::ShellNewTemplateMenuItem> items = GetFolderWindow().CollectShellNewTemplateMenuItems(pane);

    UINT nextId      = IDM_PANE_NEW_TEMPLATE_BASE;
    uint64_t written = 0u;
    for (const FolderWindow::ShellNewTemplateMenuItem& item : items)
    {
        if (item.id.empty() || item.displayName.empty() || nextId > IDM_PANE_NEW_TEMPLATE_LAST)
        {
            continue;
        }

        if (AppendMenuW(menu, MF_STRING, nextId, item.displayName.c_str()) != FALSE)
        {
            g_newTemplateMenuIdToTemplateId.emplace(nextId, item.id);
            ++nextId;
            ++written;
        }
    }

    if (written == 0u)
    {
        AppendEmptyMenuItem(menu);
    }

    perf.SetValue0(static_cast<uint64_t>(items.size()));
    perf.SetValue1(written);
}

void RebuildShellNewTemplateMenuDynamicItems(HMENU menu)
{
    RebuildShellNewTemplateMenuDynamicItems(menu, GetFolderWindow().GetFocusedPane());
}

void RebuildGoToMenuDynamicItems(FolderWindow::Pane pane, HMENU goToMenu, UINT hotPathsCommandId, UINT hotPathBaseId, UINT historyBaseId)
{
    if (! goToMenu)
    {
        return;
    }
    const int hotPathsPos = FindMenuItemPosById(goToMenu, hotPathsCommandId);
    if (hotPathsPos < 0)
    {
        return;
    }

    // Reset everything after the fixed "Hot Paths..." entry (dynamic hot paths + separator + history).
    DeleteMenuItemsFromPosition(goToMenu, hotPathsPos + 1);

    // Append hot path items.
    UINT hotPathWritten = 0;
    if (g_settings.hotPaths.has_value())
    {
        const auto& slots = g_settings.hotPaths.value().slots;
        for (size_t i = 0; i < slots.size(); ++i)
        {
            if (! slots[i].has_value() || slots[i].value().path.empty())
            {
                continue;
            }

            const auto& slot = slots[i].value();
            const UINT id    = hotPathBaseId + static_cast<UINT>(i);

            g_navigatePathMenuTargets[id] = NavigatePathMenuTarget{pane, std::filesystem::path(slot.path)};

            const wchar_t digitChar = (i < 9) ? static_cast<wchar_t>(L'1' + i) : L'0';
            std::wstring label;
            if (! slot.label.empty())
            {
                label = std::format(L"&{}: {}", digitChar, EscapeMenuLabel(slot.label));
            }
            else
            {
                label = std::format(L"&{}: {}", digitChar, EscapeMenuLabel(slot.path));
            }

            AppendMenuW(goToMenu, MF_STRING, id, label.c_str());
            ++hotPathWritten;
        }
    }

    if (hotPathWritten == 0)
    {
        AppendEmptyMenuItem(goToMenu);
    }
    AppendMenuW(goToMenu, MF_SEPARATOR, 0, nullptr);

    const std::vector<std::filesystem::path> history   = GetFolderWindow().GetFolderHistory(pane);
    const std::optional<std::filesystem::path> current = GetFolderWindow().GetCurrentPath(pane);
    const std::wstring currentText                     = current.has_value() ? current.value().wstring() : std::wstring{};

    UINT written = 0;
    for (size_t i = 0; i < history.size() && written < kHistoryMenuMaxItems; ++i)
    {
        const std::filesystem::path& entry = history[i];
        if (entry.empty())
        {
            continue;
        }

        const UINT id                 = historyBaseId + written;
        g_navigatePathMenuTargets[id] = NavigatePathMenuTarget{pane, entry};

        UINT flags = MF_STRING;
        if (! currentText.empty() && _wcsicmp(entry.c_str(), currentText.c_str()) == 0)
        {
            flags |= MF_CHECKED;
        }

        std::wstring label = EscapeMenuLabel(entry.wstring());
        if (! AppendMenuW(goToMenu, flags, id, label.c_str()))
        {
            break;
        }

        ++written;
    }

    if (written == 0)
    {
        AppendEmptyMenuItem(goToMenu);
    }
}

[[nodiscard]] std::optional<std::wstring> TryGetKnownFolderDisplayName(REFKNOWNFOLDERID folderId) noexcept
{
    wil::com_ptr_nothrow<IShellItem> folderItem;
    if (FAILED(SHGetKnownFolderItem(folderId, KF_FLAG_DEFAULT, nullptr, IID_PPV_ARGS(folderItem.put()))) || ! folderItem)
    {
        return std::nullopt;
    }

    wil::unique_cotaskmem_string rawName;
    if (FAILED(folderItem->GetDisplayName(SIGDN_NORMALDISPLAY, rawName.put())) || ! rawName)
    {
        return std::nullopt;
    }

    return EscapeMenuLabel(rawName.get());
}

[[nodiscard]] HBITMAP GetOrCreateMainMenuIconBitmap(UINT menuCommandId, const GUID& knownFolderId) noexcept
{
    const auto it = g_mainMenuIconBitmaps.find(menuCommandId);
    if (it != g_mainMenuIconBitmaps.end() && it->second)
    {
        return it->second.get();
    }

    int iconSize = GetSystemMetrics(SM_CXSMICON);
    if (iconSize <= 0)
    {
        iconSize = 16;
    }

    const auto iconIndex = IconCache::GetInstance().QuerySysIconIndexForKnownFolder(knownFolderId);
    if (! iconIndex.has_value())
    {
        return nullptr;
    }

    wil::unique_hbitmap bitmap = IconCache::GetInstance().CreateMenuBitmapFromIconIndex(iconIndex.value(), iconSize);
    if (! bitmap)
    {
        return nullptr;
    }

    auto existing = g_mainMenuIconBitmaps.find(menuCommandId);
    if (existing != g_mainMenuIconBitmaps.end())
    {
        existing->second = std::move(bitmap);
        return existing->second.get();
    }

    const HBITMAP rawBitmap = bitmap.get();
    g_mainMenuIconBitmaps.emplace(menuCommandId, std::move(bitmap));
    return rawBitmap;
}

void UpdateOpenFileExplorerMenuStockFolders(HMENU openExplorerMenu) noexcept
{
    if (! openExplorerMenu)
    {
        return;
    }

    struct FolderItem
    {
        UINT menuId;
        const GUID* knownFolderId;
    };

    static constexpr std::array<FolderItem, 7> kFolders = {
        FolderItem{IDM_APP_OPEN_FILE_EXPLORER_DESKTOP, &FOLDERID_Desktop},
        FolderItem{IDM_APP_OPEN_FILE_EXPLORER_DOCUMENTS, &FOLDERID_Documents},
        FolderItem{IDM_APP_OPEN_FILE_EXPLORER_DOWNLOADS, &FOLDERID_Downloads},
        FolderItem{IDM_APP_OPEN_FILE_EXPLORER_PICTURES, &FOLDERID_Pictures},
        FolderItem{IDM_APP_OPEN_FILE_EXPLORER_MUSIC, &FOLDERID_Music},
        FolderItem{IDM_APP_OPEN_FILE_EXPLORER_VIDEOS, &FOLDERID_Videos},
        FolderItem{IDM_APP_OPEN_FILE_EXPLORER_ONEDRIVE, &kKnownFolderIdOneDrive},
    };

    for (const FolderItem& entry : kFolders)
    {
        const std::optional<std::wstring> nameOpt = TryGetKnownFolderDisplayName(*entry.knownFolderId);
        if (! nameOpt.has_value())
        {
            EnableMenuItem(openExplorerMenu, entry.menuId, MF_BYCOMMAND | MF_GRAYED);
            continue;
        }

        std::wstring name = nameOpt.value();

        MENUITEMINFOW itemInfo{};
        itemInfo.cbSize     = sizeof(itemInfo);
        itemInfo.fMask      = MIIM_STRING;
        itemInfo.dwTypeData = name.data();
        itemInfo.cch        = static_cast<UINT>(name.size());
        SetMenuItemInfoW(openExplorerMenu, entry.menuId, FALSE, &itemInfo);

        static_cast<void>(GetOrCreateMainMenuIconBitmap(entry.menuId, *entry.knownFolderId));

        EnableMenuItem(openExplorerMenu, entry.menuId, MF_BYCOMMAND | MF_ENABLED);
    }
}

void OnInitMenuPopup(HWND hWnd, HMENU menu)
{
    if (! menu)
    {
        return;
    }

    EnsureMenuHandles(hWnd);

    if (menu == g_filesMenu)
    {
        const UINT scheduledRenameFlags = GetFolderWindow().CanScheduleRename(GetFolderWindow().GetActivePane()) ? MF_ENABLED : MF_GRAYED;
        EnableMenuItem(menu, IDM_PANE_BATCH_RENAME, MF_BYCOMMAND | scheduledRenameFlags);
        EnableMenuItem(menu, IDM_PANE_CHANGE_CASE, MF_BYCOMMAND | scheduledRenameFlags);
        return;
    }

    if (menu == g_viewWithMenu)
    {
        RebuildFileActionMenuDynamicItems(menu, true);
        return;
    }

    if (menu == g_editWithMenu)
    {
        RebuildFileActionMenuDynamicItems(menu, false);
        return;
    }

    if (menu == g_userMenu)
    {
        RebuildUserMenuDynamicItems(menu);
        return;
    }

    if (menu == g_newTemplateMenu)
    {
        RebuildShellNewTemplateMenuDynamicItems(menu);
        return;
    }

    if (menu == g_viewPluginsMenu)
    {
        RebuildPluginsMenuDynamicItems(hWnd);
        return;
    }

    if (menu == g_openFileExplorerMenu)
    {
        UpdateOpenFileExplorerMenuStockFolders(menu);
        return;
    }

    if (menu != g_leftGoToMenu && menu != g_rightGoToMenu && menu != g_leftSortMenu && menu != g_rightSortMenu && menu != g_leftDisplayMenu &&
        menu != g_rightDisplayMenu && menu != g_leftShowMenu && menu != g_rightShowMenu && menu != g_viewMenu && menu != g_editMenu &&
        menu != g_editAdvancedMenu && menu != g_leftPaneMenu && menu != g_rightPaneMenu)
    {
        return;
    }

    g_navigatePathMenuTargets.clear();
    RebuildGoToMenuDynamicItems(FolderWindow::Pane::Left, g_leftGoToMenu, IDM_LEFT_HOT_PATHS, IDM_LEFT_HOT_PATH_BASE, IDM_LEFT_HISTORY_BASE);
    RebuildGoToMenuDynamicItems(FolderWindow::Pane::Right, g_rightGoToMenu, IDM_RIGHT_HOT_PATHS, IDM_RIGHT_HOT_PATH_BASE, IDM_RIGHT_HISTORY_BASE);
    UpdatePaneMenuChecks();
}

void SplitMenuText(std::wstring_view raw, std::wstring& text, std::wstring& shortcut)
{
    const size_t tabPos = raw.find(L'\t');
    if (tabPos == std::wstring_view::npos)
    {
        text.assign(raw);
        shortcut.clear();
        return;
    }

    text.assign(raw.substr(0, tabPos));
    shortcut.assign(raw.substr(tabPos + 1));
}

[[nodiscard]] std::wstring StripMenuMnemonicMarkers(std::wstring_view text)
{
    std::wstring result;
    result.reserve(text.size());

    for (size_t index = 0; index < text.size(); ++index)
    {
        if (text[index] != L'&')
        {
            result.push_back(text[index]);
            continue;
        }

        if ((index + 1u) < text.size() && text[index + 1u] == L'&')
        {
            result.push_back(L'&');
            ++index;
        }
    }

    return result;
}

[[nodiscard]] wchar_t FindMenuMnemonic(std::wstring_view text) noexcept
{
    for (size_t index = 0; index < text.size(); ++index)
    {
        if (text[index] != L'&')
        {
            continue;
        }

        if ((index + 1u) >= text.size())
        {
            break;
        }

        if (text[index + 1u] == L'&')
        {
            ++index;
            continue;
        }

        return static_cast<wchar_t>(std::towupper(static_cast<wint_t>(text[index + 1u])));
    }

    return L'\0';
}

[[nodiscard]] std::wstring VkToMenuShortcutText(uint32_t vk) noexcept
{
    vk &= 0xFFu;

    if (vk >= VK_F1 && vk <= VK_F24)
    {
        return std::format(L"F{}", static_cast<unsigned>(vk - VK_F1 + 1));
    }

    if ((vk >= static_cast<uint32_t>('0') && vk <= static_cast<uint32_t>('9')) || (vk >= static_cast<uint32_t>('A') && vk <= static_cast<uint32_t>('Z')))
    {
        wchar_t buf[2]{};
        buf[0] = static_cast<wchar_t>(vk);
        buf[1] = L'\0';
        return buf;
    }

    UINT scanCode = MapVirtualKeyW(vk, MAPVK_VK_TO_VSC);
    if (scanCode == 0)
    {
        return std::format(L"VK_{:02X}", static_cast<unsigned>(vk));
    }

    bool extended = false;
    switch (vk)
    {
        case VK_LEFT:
        case VK_UP:
        case VK_RIGHT:
        case VK_DOWN:
        case VK_PRIOR:
        case VK_NEXT:
        case VK_END:
        case VK_HOME:
        case VK_INSERT:
        case VK_DELETE: extended = true; break;
    }

    LPARAM lParam = static_cast<LPARAM>(scanCode) << 16;
    if (extended)
    {
        lParam |= (1 << 24);
    }

    wchar_t keyName[64]{};
    const int length = GetKeyNameTextW(static_cast<LONG>(lParam), keyName, static_cast<int>(std::size(keyName)));
    if (length > 0)
    {
        return std::wstring(keyName, static_cast<size_t>(length));
    }

    return std::format(L"VK_{:02X}", static_cast<unsigned>(vk));
}

[[nodiscard]] std::wstring FormatMenuChordText(uint32_t vk, uint32_t modifiers) noexcept
{
    std::wstring result;
    auto appendPart = [&](std::wstring_view part)
    {
        if (part.empty())
        {
            return;
        }
        if (! result.empty())
        {
            result.append(L"+");
        }
        result.append(part);
    };

    const uint32_t maskedMods = modifiers & 0x7u;
    if ((maskedMods & ShortcutManager::kModCtrl) != 0)
    {
        appendPart(LoadEmbeddedStringResource(nullptr, IDS_MOD_CTRL));
    }
    if ((maskedMods & ShortcutManager::kModAlt) != 0)
    {
        appendPart(LoadStringResource(nullptr, IDS_MOD_ALT));
    }
    if ((maskedMods & ShortcutManager::kModShift) != 0)
    {
        appendPart(LoadStringResource(nullptr, IDS_MOD_SHIFT));
    }

    appendPart(VkToMenuShortcutText(vk));
    return result;
}

[[nodiscard]] std::optional<std::wstring_view> TryGetCommandIdForMenuShortcut(UINT menuCommandId) noexcept
{
    if (menuCommandId == 0)
    {
        return std::nullopt;
    }

    if (const CommandInfo* info = FindCommandInfoByWmCommandId(menuCommandId))
    {
        return info->id;
    }

    switch (menuCommandId)
    {
        case IDM_LEFT_CHANGE_DRIVE: return L"cmd/app/openLeftDriveMenu";
        case IDM_RIGHT_CHANGE_DRIVE: return L"cmd/app/openRightDriveMenu";

        case IDM_LEFT_GO_TO_BACK:
        case IDM_RIGHT_GO_TO_BACK: return L"cmd/pane/historyBack";
        case IDM_LEFT_GO_TO_FORWARD:
        case IDM_RIGHT_GO_TO_FORWARD: return L"cmd/pane/historyForward";
        case IDM_LEFT_GO_TO_PARENT_DIRECTORY:
        case IDM_RIGHT_GO_TO_PARENT_DIRECTORY: return L"cmd/pane/upOneDirectory";
        case IDM_LEFT_GO_TO_ROOT_DIRECTORY:
        case IDM_RIGHT_GO_TO_ROOT_DIRECTORY: return L"cmd/pane/goRootDirectory";
        case IDM_LEFT_GO_TO_PATH_FROM_OTHER_PANE:
        case IDM_RIGHT_GO_TO_PATH_FROM_OTHER_PANE: return L"cmd/pane/setPathFromOtherPane";
        case IDM_LEFT_HOT_PATHS:
        case IDM_RIGHT_HOT_PATHS: return L"cmd/pane/hotPaths";

        case IDM_LEFT_DISPLAY_BRIEF:
        case IDM_RIGHT_DISPLAY_BRIEF: return L"cmd/pane/display/brief";
        case IDM_LEFT_DISPLAY_DETAILED:
        case IDM_RIGHT_DISPLAY_DETAILED: return L"cmd/pane/display/detailed";
        case IDM_LEFT_DISPLAY_EXTRA_DETAILED:
        case IDM_RIGHT_DISPLAY_EXTRA_DETAILED: return L"cmd/pane/display/extraDetailed";
        case IDM_LEFT_DISPLAY_THUMBNAILS:
        case IDM_RIGHT_DISPLAY_THUMBNAILS: return L"cmd/pane/viewOptions/toggleThumbnails";
        case IDM_LEFT_PREVIEW_PANE:
        case IDM_RIGHT_PREVIEW_PANE: return L"cmd/pane/viewOptions/togglePreviewPane";
        case IDM_LEFT_TERMINAL_PANE:
        case IDM_RIGHT_TERMINAL_PANE: return L"cmd/pane/openCommandShell";

        case IDM_LEFT_SORT_NONE:
        case IDM_RIGHT_SORT_NONE: return L"cmd/pane/sort/none";
        case IDM_LEFT_SORT_NAME:
        case IDM_RIGHT_SORT_NAME: return L"cmd/pane/sort/name";
        case IDM_LEFT_SORT_EXTENSION:
        case IDM_RIGHT_SORT_EXTENSION: return L"cmd/pane/sort/extension";
        case IDM_LEFT_SORT_TIME:
        case IDM_RIGHT_SORT_TIME: return L"cmd/pane/sort/time";
        case IDM_LEFT_SORT_SIZE:
        case IDM_RIGHT_SORT_SIZE: return L"cmd/pane/sort/size";
        case IDM_LEFT_SORT_ATTRIBUTES:
        case IDM_RIGHT_SORT_ATTRIBUTES: return L"cmd/pane/sort/attributes";

        case IDM_LEFT_ZOOM_PANEL:
        case IDM_RIGHT_ZOOM_PANEL: return L"cmd/pane/zoomPanel";
        case IDM_LEFT_SHOW_HIDDEN_FILES:
        case IDM_RIGHT_SHOW_HIDDEN_FILES: return L"cmd/pane/viewOptions/toggleHiddenFiles";
        case IDM_LEFT_SHOW_SYSTEM_FILES:
        case IDM_RIGHT_SHOW_SYSTEM_FILES: return L"cmd/pane/viewOptions/toggleSystemFiles";
        case IDM_LEFT_SHOW_FILE_EXTENSIONS:
        case IDM_RIGHT_SHOW_FILE_EXTENSIONS: return L"cmd/pane/viewOptions/toggleFileExtensions";
        case IDM_LEFT_FILTER:
        case IDM_RIGHT_FILTER: return L"cmd/pane/filter";
        case IDM_LEFT_REFRESH:
        case IDM_RIGHT_REFRESH: return L"cmd/pane/refresh";
        case IDM_LEFT_FILTER_BAR:
        case IDM_RIGHT_FILTER_BAR: return L"cmd/pane/viewOptions/toggleFilterBar";
        case IDM_LEFT_NAVIGATION_BAR:
        case IDM_RIGHT_NAVIGATION_BAR: return L"cmd/pane/viewOptions/toggleNavigationBar";
        case IDM_LEFT_STATUSBAR:
        case IDM_RIGHT_STATUSBAR: return L"cmd/pane/viewOptions/toggleStatusBar";
    }

    return std::nullopt;
}

[[nodiscard]] std::optional<std::wstring> TryGetShortcutTextForCommandId(std::wstring_view commandId) noexcept
{
    if (commandId.empty())
    {
        return std::nullopt;
    }

    if (g_settings.shortcuts.has_value())
    {
        const Common::Settings::ShortcutsSettings& shortcuts = g_settings.shortcuts.value();

        const auto findBinding = [&](const std::vector<Common::Settings::ShortcutBinding>& bindings) -> std::optional<std::wstring>
        {
            for (const auto& binding : bindings)
            {
                if (binding.commandId.empty())
                {
                    continue;
                }

                if (std::wstring_view(binding.commandId) != commandId)
                {
                    continue;
                }

                return FormatMenuChordText(binding.vk, binding.modifiers);
            }

            return std::nullopt;
        };

        if (std::optional<std::wstring> found = findBinding(shortcuts.functionBar))
        {
            return found;
        }

        if (std::optional<std::wstring> found = findBinding(shortcuts.folderView))
        {
            return found;
        }
    }

    return std::nullopt;
}

[[nodiscard]] bool TryGetMenuItemPresentationText(HMENU menu, UINT position, std::wstring& outText, std::wstring& outShortcut) noexcept
{
    outText.clear();
    outShortcut.clear();

    std::array<wchar_t, 512> buffer{};
    const int length = GetMenuStringW(menu, position, buffer.data(), static_cast<int>(buffer.size()), MF_BYPOSITION);
    if (length <= 0)
    {
        return false;
    }

    SplitMenuText(std::wstring_view(buffer.data(), static_cast<size_t>(length)), outText, outShortcut);
    return true;
}

[[nodiscard]] std::optional<std::wstring> TryGetDynamicMenuShortcutText(UINT menuCommandId) noexcept
{
    if (const std::optional<std::wstring_view> commandIdOpt = TryGetCommandIdForMenuShortcut(menuCommandId); commandIdOpt.has_value())
    {
        return TryGetShortcutTextForCommandId(commandIdOpt.value());
    }

    if ((menuCommandId >= IDM_LEFT_HOT_PATH_BASE && menuCommandId < (IDM_LEFT_HOT_PATH_BASE + 10u)) ||
        (menuCommandId >= IDM_RIGHT_HOT_PATH_BASE && menuCommandId < (IDM_RIGHT_HOT_PATH_BASE + 10u)))
    {
        const UINT base    = (menuCommandId >= IDM_RIGHT_HOT_PATH_BASE) ? IDM_RIGHT_HOT_PATH_BASE : IDM_LEFT_HOT_PATH_BASE;
        const UINT slotIdx = menuCommandId - base;

        const wchar_t digitChar = (slotIdx < 9u) ? static_cast<wchar_t>(L'1' + slotIdx) : L'0';
        std::wstring commandId  = L"cmd/pane/hotPath/";
        commandId.push_back(digitChar);
        return TryGetShortcutTextForCommandId(commandId);
    }

    return std::nullopt;
}

[[nodiscard]] std::vector<DxUi::MenuFlyoutItem> ConvertHMenuToDxFlyoutItems(HMENU menu) noexcept
{
    using DxUi::MenuFlyoutItem;
    using DxUi::MenuItemKind;

    std::vector<MenuFlyoutItem> items;
    if (! menu)
    {
        return items;
    }

    const int itemCount = GetMenuItemCount(menu);
    if (itemCount <= 0)
    {
        return items;
    }

    items.reserve(static_cast<size_t>(itemCount));
    for (UINT position = 0; position < static_cast<UINT>(itemCount); ++position)
    {
        MENUITEMINFOW itemInfo{};
        itemInfo.cbSize = sizeof(itemInfo);
        itemInfo.fMask  = MIIM_FTYPE | MIIM_ID | MIIM_STATE | MIIM_SUBMENU;
        if (! GetMenuItemInfoW(menu, position, TRUE, &itemInfo))
        {
            continue;
        }

        MenuFlyoutItem item{};
        if ((itemInfo.fType & MFT_SEPARATOR) != 0)
        {
            item.kind = MenuItemKind::Separator;
            items.push_back(std::move(item));
            continue;
        }

        std::wstring text;
        std::wstring shortcut;
        if (TryGetMenuItemPresentationText(menu, position, text, shortcut))
        {
            item.text            = StripMenuMnemonicMarkers(text);
            item.acceleratorText = shortcut;
        }

        item.commandId = static_cast<int>(itemInfo.wID);
        item.enabled   = (itemInfo.fState & MFS_GRAYED) == 0;
        item.checked   = (itemInfo.fState & MFS_CHECKED) != 0;

        if ((itemInfo.fType & MFT_RADIOCHECK) != 0)
        {
            item.kind = MenuItemKind::Radio;
        }
        else if (item.checked)
        {
            item.kind = MenuItemKind::Toggle;
        }

        if (const std::optional<std::wstring> shortcutText = TryGetDynamicMenuShortcutText(itemInfo.wID); shortcutText.has_value())
        {
            item.acceleratorText = shortcutText.value();
        }

        if (const wchar_t iconGlyph = GetMainMenuCommandIconGlyph(itemInfo.wID); iconGlyph != 0)
        {
            item.iconGlyph.assign(1u, iconGlyph);
        }

        if (itemInfo.hSubMenu)
        {
            item.children = ConvertHMenuToDxFlyoutItems(itemInfo.hSubMenu);
        }

        items.push_back(std::move(item));
    }

    return items;
}

[[nodiscard]] std::vector<DxUi::MenuBarItem> BuildDxMenuBarItems(HMENU menu) noexcept
{
    std::vector<DxUi::MenuBarItem> items;
    if (! menu)
    {
        return items;
    }

    const int itemCount = GetMenuItemCount(menu);
    if (itemCount <= 0)
    {
        return items;
    }

    items.reserve(static_cast<size_t>(itemCount));
    for (UINT position = 0; position < static_cast<UINT>(itemCount); ++position)
    {
        MENUITEMINFOW itemInfo{};
        itemInfo.cbSize = sizeof(itemInfo);
        itemInfo.fMask  = MIIM_FTYPE | MIIM_STATE | MIIM_SUBMENU;
        if (! GetMenuItemInfoW(menu, position, TRUE, &itemInfo))
        {
            continue;
        }

        if ((itemInfo.fType & MFT_SEPARATOR) != 0 || itemInfo.hSubMenu == nullptr)
        {
            continue;
        }

        std::wstring text;
        std::wstring shortcut;
        if (! TryGetMenuItemPresentationText(menu, position, text, shortcut) || text.empty())
        {
            continue;
        }

        DxUi::MenuBarItem item{};
        item.text           = StripMenuMnemonicMarkers(text);
        item.mnemonic       = FindMenuMnemonic(text);
        item.enabled        = (itemInfo.fState & MFS_GRAYED) == 0;
        item.rightJustified = (itemInfo.fType & MFT_RIGHTJUSTIFY) != 0;
        item.sourceIndex    = static_cast<size_t>(position);
        items.push_back(std::move(item));
    }

    return items;
}

[[nodiscard]] const wchar_t* MainMenuTraceMessageName(UINT message) noexcept
{
    switch (message)
    {
        case WM_MOUSEMOVE: return L"WM_MOUSEMOVE";
        case WM_LBUTTONDOWN: return L"WM_LBUTTONDOWN";
        case WM_LBUTTONUP: return L"WM_LBUTTONUP";
        case WM_RBUTTONDOWN: return L"WM_RBUTTONDOWN";
        case WM_RBUTTONUP: return L"WM_RBUTTONUP";
        case WM_CAPTURECHANGED: return L"WM_CAPTURECHANGED";
        case WM_KILLFOCUS: return L"WM_KILLFOCUS";
        case WM_SETFOCUS: return L"WM_SETFOCUS";
        case WM_CANCELMODE: return L"WM_CANCELMODE";
        default: return L"message";
    }
}

[[nodiscard]] bool IsMainMenuTraceMessage(UINT message) noexcept
{
    switch (message)
    {
        case WM_MOUSEMOVE:
        case WM_LBUTTONDOWN:
        case WM_LBUTTONUP:
        case WM_RBUTTONDOWN:
        case WM_RBUTTONUP:
        case WM_CAPTURECHANGED:
        case WM_KILLFOCUS:
        case WM_SETFOCUS:
        case WM_CANCELMODE: return true;
        default: return false;
    }
}

[[nodiscard]] int OptionalMenuIndexForTrace(std::optional<size_t> index) noexcept
{
    return index.has_value() && index.value() <= static_cast<size_t>(std::numeric_limits<int>::max()) ? static_cast<int>(index.value()) : -1;
}

class MainMenuBarHost final
{
public:
    MainMenuBarHost()                                  = default;
    MainMenuBarHost(const MainMenuBarHost&)            = delete;
    MainMenuBarHost& operator=(const MainMenuBarHost&) = delete;
    MainMenuBarHost(MainMenuBarHost&&)                 = delete;
    MainMenuBarHost& operator=(MainMenuBarHost&&)      = delete;

    ~MainMenuBarHost() noexcept
    {
        Destroy();
    }

    [[nodiscard]] bool EnsureCreated(HWND ownerWindow) noexcept
    {
        if (! ownerWindow || IsWindow(ownerWindow) == FALSE)
        {
            return false;
        }

        _ownerWindow = ownerWindow;
        if (_hwnd && IsWindow(_hwnd.get()) != FALSE)
        {
            return true;
        }

        HINSTANCE instance = GetModuleHandleW(nullptr);
        if (! EnsureWindowClass(instance))
        {
            return false;
        }

        HWND hwnd = CreateWindowExW(0, kWindowClassName, L"", WS_CHILD | WS_CLIPCHILDREN | WS_CLIPSIBLINGS, 0, 0, 1, 1, ownerWindow, nullptr, instance, this);
        if (! hwnd)
        {
            return false;
        }

        _hwnd.reset(hwnd);
        const DxUi::Failure::Scope failureScope;
        if (! _host.Attach(hwnd))
        {
            _hwnd.reset();
            return false;
        }

        _host.SetOnEscape([this]() noexcept
        {
            if (g_menuBarTemporarilyShown && ! g_menuBarVisible)
            {
                DismissTemporaryBar();
            }
            static_cast<void>(GetFolderWindow().TryRestoreActivePaneFolderViewFocus());
            return true;
        });

        auto menuBar = std::make_unique<DxUi::MenuBar>();
        _menuBar     = menuBar.get();
        _host.SetRoot(std::move(menuBar));
        _host.SetTheme(MakeAppThemeDxPalette(_theme));
        SyncMenuModel();
        Debug::Info(L"RedSalamander::MenuTrace MainMenu host-created owner={:#x} host={:#x} visible={} menu={:#x} itemCount={}",
                    reinterpret_cast<uintptr_t>(_ownerWindow),
                    reinterpret_cast<uintptr_t>(_hwnd.get()),
                    ShouldShow() ? L"true" : L"false",
                    reinterpret_cast<uintptr_t>(g_mainMenuHandle),
                    _menuBar ? _menuBar->GetItems().size() : 0u);
        return true;
    }

    void Destroy() noexcept
    {
        const HWND hwnd = _hwnd.get();
        _host.Detach();
        ResetDestroyedWindowState();
        if (hwnd && IsWindow(hwnd) != FALSE)
        {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
        }
        _hwnd.reset();
    }

    void SetTheme(const AppTheme& theme) noexcept
    {
        _theme = theme;
        if (_hwnd && IsWindow(_hwnd.get()) != FALSE)
        {
            _host.SetTheme(MakeAppThemeDxPalette(_theme));
            UpdateLayout();
        }
    }

    void SyncMenuModel() noexcept
    {
        if (! _menuBar)
        {
            return;
        }

        EnsureMenuHandles(_ownerWindow);
        _menuBar->SetItems(BuildDxMenuBarItems(g_mainMenuHandle));
        _menuBar->SetOnOpenItem([this](size_t index, POINT screenPoint, bool keyboardInvocation) { OpenPopup(index, screenPoint, keyboardInvocation); });
        _menuBar->SetOnHoverChanged([this](std::optional<size_t> hoverIndex) { PostPendingMenuBarHoverRootSwitch(hoverIndex); });
        UpdateSelectedIndexSnapshot();
    }

    void UpdateLayout() noexcept
    {
        if (! _ownerWindow || ! _hwnd || IsWindow(_hwnd.get()) == FALSE)
        {
            return;
        }

        RECT client{};
        if (! GetClientRect(_ownerWindow, &client))
        {
            return;
        }

        const bool visible = ShouldShow();
        const int width    = client.right - client.left;
        const int height   = visible ? GetVisibleHeightPx() : 0;
        MoveWindow(_hwnd.get(), client.left, client.top, width, height, TRUE);
        ShowWindow(_hwnd.get(), visible ? SW_SHOWNA : SW_HIDE);
        SyncMenuModel();
    }

    [[nodiscard]] int GetVisibleHeightPx() const noexcept
    {
        const UINT dpi      = _ownerWindow && IsWindow(_ownerWindow) != FALSE ? GetDpiForWindow(_ownerWindow) : USER_DEFAULT_SCREEN_DPI;
        const int heightDip = _theme.compactMode ? 26 : 32;
        return MulDiv(heightDip, static_cast<int>(dpi == 0u ? USER_DEFAULT_SCREEN_DPI : dpi), USER_DEFAULT_SCREEN_DPI);
    }

    [[nodiscard]] bool FocusFirstItem() noexcept
    {
        if (! _menuBar || ! _hwnd || IsWindow(_hwnd.get()) == FALSE)
        {
            return false;
        }

        const auto items = _menuBar->GetItems();
        if (items.empty())
        {
            return false;
        }

        CaptureFocusRestoreTarget();
        _menuBar->SetSelectedIndex(0u);
        UpdateSelectedIndexSnapshot();
        SetFocus(_hwnd.get());
        _host.SetFocusControl(_menuBar);
        return true;
    }

    [[nodiscard]] bool ActivateMnemonic(wchar_t mnemonic) noexcept
    {
        if (! _menuBar || ! _hwnd || IsWindow(_hwnd.get()) == FALSE)
        {
            return false;
        }

        CaptureFocusRestoreTarget();
        SetFocus(_hwnd.get());
        const bool activated = _menuBar->ActivateMnemonic(_host, mnemonic);
        UpdateSelectedIndexSnapshot();
        return activated;
    }

    [[nodiscard]] HWND GetHwnd() const noexcept
    {
        return _hwnd.get();
    }

    [[nodiscard]] std::optional<size_t> GetSelectedIndex() const noexcept
    {
        const int selectedIndex = _selectedIndexSnapshot.load(std::memory_order_acquire);
        return selectedIndex >= 0 ? std::optional<size_t>{static_cast<size_t>(selectedIndex)} : std::nullopt;
    }

    [[nodiscard]] size_t GetVisualHighlightCount() const noexcept
    {
        const int highlightCount = _visualHighlightCountSnapshot.load(std::memory_order_acquire);
        return highlightCount > 0 ? static_cast<size_t>(highlightCount) : 0u;
    }

    [[nodiscard]] std::optional<size_t> GetVisualHighlightIndex() const noexcept
    {
        const int highlightIndex = _visualHighlightIndexSnapshot.load(std::memory_order_acquire);
        return highlightIndex >= 0 ? std::optional<size_t>{static_cast<size_t>(highlightIndex)} : std::nullopt;
    }

    [[nodiscard]] uint64_t GetRenderCount() const noexcept
    {
#if defined(ENABLE_TESTS)
        return _host.DebugGetRenderCount();
#else
        return 0u;
#endif
    }

    [[nodiscard]] bool GetItemLabel(size_t index, std::wstring& outText) const noexcept
    {
        outText.clear();
        if (! _menuBar)
        {
            return false;
        }

        const std::span<const DxUi::MenuBarItem> items = _menuBar->GetItems();
        if (index >= items.size())
        {
            return false;
        }

        outText.assign(items[index].text);
        return true;
    }

    [[nodiscard]] bool GetItemSourceIndex(size_t index, size_t& outSourceIndex) const noexcept
    {
        outSourceIndex = 0u;
        if (! _menuBar)
        {
            return false;
        }

        const std::span<const DxUi::MenuBarItem> items = _menuBar->GetItems();
        if (index >= items.size())
        {
            return false;
        }

        outSourceIndex = items[index].sourceIndex;
        return true;
    }

    [[nodiscard]] bool GetItemScreenRect(size_t index, RECT& rectPx) const noexcept
    {
        return _menuBar && _hwnd && IsWindow(_hwnd.get()) != FALSE && _menuBar->TryGetItemScreenRect(_host, index, rectPx);
    }

    [[nodiscard]] bool HitTestItemScreenPoint(POINT screenPoint, size_t& outIndex) const noexcept
    {
        outIndex                             = 0u;
        const std::optional<size_t> hitIndex = HitTestScreenPoint(screenPoint);
        if (! hitIndex.has_value())
        {
            return false;
        }

        outIndex = hitIndex.value();
        return true;
    }

#ifdef ENABLE_TESTS
    void DebugSetHoverSuppressionCursorOverride(const std::optional<POINT>& point) noexcept
    {
        const std::lock_guard lock(_debugMenuBarSuppressionCursorOverrideMutex);
        _debugMenuBarSuppressionCursorOverride = point;
    }
#endif

private:
    static constexpr wchar_t kWindowClassName[] = L"RedSalamander.DxMainMenuBar";

    [[nodiscard]] bool EnsureWindowClass(HINSTANCE instance) noexcept
    {
        static ATOM atom = 0;
        if (atom != 0)
        {
            return true;
        }

        WNDCLASSEXW windowClass{};
        windowClass.cbSize        = sizeof(windowClass);
        windowClass.style         = CS_HREDRAW | CS_VREDRAW;
        windowClass.lpfnWndProc   = &MainMenuBarHost::WndProc;
        windowClass.hInstance     = instance;
        windowClass.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
        windowClass.hbrBackground = nullptr;
        windowClass.lpszClassName = kWindowClassName;
        atom                      = RegisterClassExW(&windowClass);
        return atom != 0;
    }

    [[nodiscard]] bool ShouldShow() const noexcept
    {
        return g_menuBarVisible || g_menuBarTemporarilyShown;
    }

    void CaptureFocusRestoreTarget() noexcept
    {
        DxUi::CaptureFocusRestoreTarget(_ownerWindow, _hwnd.get(), _focusRestoreHwnd);
    }

    [[nodiscard]] bool RestoreCapturedFocus() noexcept
    {
        return DxUi::RestoreCapturedFocus(_focusRestoreHwnd);
    }

    void ClearMenuSessionFocusState() noexcept
    {
        DrainPendingMenuBarHoverMessages();
        ArmMenuBarHoverSuppressionAtCursor();
        if (_menuBar)
        {
            _menuBar->ClearInteractionState();
        }
        _host.SetFocusControl(nullptr);
        UpdateSelectedIndexSnapshot();
    }

    void DrainPendingMenuBarHoverMessages() noexcept
    {
        if (! _hwnd || IsWindow(_hwnd.get()) == FALSE)
        {
            return;
        }

        MSG message{};
        while (PeekMessageW(&message, _hwnd.get(), WM_MOUSEMOVE, WM_MOUSEMOVE, PM_REMOVE) != FALSE)
        {
            // Discard stale hover messages queued while the popup owned the nested loop.
        }
    }

    // Returns the live cursor point used to arm menu-bar stale-hover suppression. Production
    // reads the real OS cursor; self-tests may inject a deterministic point so they can drive
    // the suppression with synthetic delivered messages instead of warping the real cursor.
    [[nodiscard]] bool ReadHoverSuppressionCursor(POINT& cursor) const noexcept
    {
#ifdef ENABLE_TESTS
        {
            const std::lock_guard lock(_debugMenuBarSuppressionCursorOverrideMutex);
            if (_debugMenuBarSuppressionCursorOverride.has_value())
            {
                cursor = _debugMenuBarSuppressionCursorOverride.value();
                return true;
            }
        }
#endif
        return GetCursorPos(&cursor) != FALSE; // getcursorpos-allow: menu-bar stale-hover suppression only
    }

    void ArmMenuBarHoverSuppressionAtCursor() noexcept
    {
        _suppressedMenuBarHoverPoint.reset();
        if (! _menuBar || ! _hwnd || IsWindow(_hwnd.get()) == FALSE)
        {
            return;
        }

        POINT cursor{};
        if (! ReadHoverSuppressionCursor(cursor))
        {
            return;
        }
        if (! HitTestScreenPoint(cursor).has_value())
        {
            return;
        }

        _suppressedMenuBarHoverPoint = cursor;
    }

    void ArmMismatchedLiveCursorHoverSuppression(size_t activeIndex) noexcept
    {
        _suppressedMenuBarHoverPoint.reset();
        if (! _menuBar || ! _hwnd || IsWindow(_hwnd.get()) == FALSE)
        {
            return;
        }

        POINT cursor{};
        if (! ReadHoverSuppressionCursor(cursor))
        {
            return;
        }

        const std::optional<size_t> cursorHit = HitTestScreenPoint(cursor);
        if (cursorHit.has_value() && cursorHit.value() != activeIndex)
        {
            _suppressedMenuBarHoverPoint = cursor;
        }
    }

    [[nodiscard]] bool ShouldSuppressMenuBarHoverAtScreenPoint(POINT screenPoint) noexcept
    {
        if (! _suppressedMenuBarHoverPoint.has_value())
        {
            return false;
        }

        const POINT suppressedPoint = _suppressedMenuBarHoverPoint.value();
        if (screenPoint.x == suppressedPoint.x && screenPoint.y == suppressedPoint.y)
        {
            return true;
        }

        _suppressedMenuBarHoverPoint.reset();
        return false;
    }

    [[nodiscard]] bool ShouldSuppressMenuBarHoverAtPoint(HWND hwnd, LPARAM lParam) noexcept
    {
        POINT screenPoint{static_cast<LONG>(static_cast<short>(LOWORD(static_cast<DWORD_PTR>(lParam)))),
                          static_cast<LONG>(static_cast<short>(HIWORD(static_cast<DWORD_PTR>(lParam))))};
        if (ClientToScreen(hwnd, &screenPoint) == FALSE)
        {
            _suppressedMenuBarHoverPoint.reset();
            return false;
        }

        return ShouldSuppressMenuBarHoverAtScreenPoint(screenPoint);
    }

    [[nodiscard]] bool RestoreFocusAfterMenuSession() noexcept
    {
        ClearMenuSessionFocusState();
        if (RestoreCapturedFocus())
        {
            return true;
        }
        if (GetFolderWindow().GetFocusedFolderViewHwnd() != nullptr)
        {
            return true;
        }
        if (GetFolderWindow().TryRestoreActivePaneFolderViewFocus())
        {
            return true;
        }
        if (_ownerWindow && IsWindow(_ownerWindow) != FALSE)
        {
            SetFocus(_ownerWindow);
            return GetFocus() == _ownerWindow;
        }
        return false;
    }

    [[nodiscard]] std::optional<size_t> HitTestScreenPoint(POINT screenPoint) const noexcept
    {
        if (! _menuBar || ! _hwnd || IsWindow(_hwnd.get()) == FALSE)
        {
            return std::nullopt;
        }

        const std::optional<DxUi::PointDip> pointDip = _host.ScreenPointToDipPoint(screenPoint);
        if (! pointDip.has_value())
        {
            return std::nullopt;
        }

        return _menuBar->HitTestPoint(_host, pointDip.value());
    }

    [[nodiscard]] std::optional<size_t> ResolveRawMenuIndex(size_t visualIndex) const noexcept
    {
        if (! _menuBar)
        {
            return std::nullopt;
        }

        const auto items = _menuBar->GetItems();
        if (visualIndex >= items.size())
        {
            return std::nullopt;
        }

        const size_t sourceIndex = items[visualIndex].sourceIndex;
        return sourceIndex == static_cast<size_t>(-1) ? std::optional<size_t>{visualIndex} : std::optional<size_t>{sourceIndex};
    }

    [[nodiscard]] std::optional<POINT> GetItemAnchorScreenPoint(size_t index) const noexcept
    {
        RECT itemRectPx{};
        if (! GetItemScreenRect(index, itemRectPx))
        {
            return std::nullopt;
        }

        return POINT{itemRectPx.left, itemRectPx.bottom};
    }

    [[nodiscard]] std::optional<size_t> FindNextEnabledItem(size_t currentIndex, bool forward) const noexcept
    {
        if (! _menuBar)
        {
            return std::nullopt;
        }

        const auto items = _menuBar->GetItems();
        if (items.empty() || currentIndex >= items.size())
        {
            return std::nullopt;
        }

        for (size_t step = 1u; step <= items.size(); ++step)
        {
            const size_t nextIndex = forward ? ((currentIndex + step) % items.size()) : ((currentIndex + items.size() - (step % items.size())) % items.size());
            if (items[nextIndex].enabled)
            {
                return nextIndex;
            }
        }

        return std::nullopt;
    }

    [[nodiscard]] std::optional<DxUi::ContextMenuRootSwitchRequest> BuildRootSwitchRequest(size_t index) noexcept
    {
        if (! _ownerWindow || ! g_mainMenuHandle || ! _menuBar)
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu build-root-switch rejected index={} owner={:#x} menu={:#x} hasMenuBar={}",
                        index,
                        reinterpret_cast<uintptr_t>(_ownerWindow),
                        reinterpret_cast<uintptr_t>(g_mainMenuHandle),
                        _menuBar ? L"true" : L"false");
            return std::nullopt;
        }

        const std::optional<size_t> rawIndex = ResolveRawMenuIndex(index);
        if (! rawIndex.has_value())
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu build-root-switch no-raw-index index={}", index);
            return std::nullopt;
        }

        const HMENU popupMenu = GetSubMenu(g_mainMenuHandle, static_cast<int>(rawIndex.value()));
        if (! popupMenu)
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu build-root-switch no-popup index={} rawIndex={}", index, rawIndex.value());
            return std::nullopt;
        }

        OnInitMenuPopup(_ownerWindow, popupMenu);
        SyncMenuModel();

        const std::optional<POINT> screenPoint = GetItemAnchorScreenPoint(index);
        if (! screenPoint.has_value())
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu build-root-switch no-anchor index={} rawIndex={}", index, rawIndex.value());
            return std::nullopt;
        }

        DxUi::ContextMenuRootSwitchRequest request{};
        request.screenPoint = screenPoint.value();
        request.items       = ConvertHMenuToDxFlyoutItems(popupMenu);
        if (request.items.empty())
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu build-root-switch empty-items index={} rawIndex={} point=({}, {})",
                        index,
                        rawIndex.value(),
                        screenPoint->x,
                        screenPoint->y);
            return std::nullopt;
        }
        SetActiveMenuBarRoot(index, true);
        Debug::Info(L"RedSalamander::MenuTrace MainMenu build-root-switch accepted index={} rawIndex={} point=({}, {}) items={}",
                    index,
                    rawIndex.value(),
                    screenPoint->x,
                    screenPoint->y,
                    request.items.size());
        return request;
    }

    [[nodiscard]] std::optional<DxUi::ContextMenuRootSwitchRequest> TryBuildRootSwitchFromVisualIndex(size_t targetIndex, std::wstring_view source) noexcept
    {
        if (! _activePopupIndex.has_value())
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch {} no-active target={}", source, targetIndex);
            return std::nullopt;
        }

        const size_t activeIndex = _activePopupIndex.value();
        if (targetIndex == activeIndex)
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch {} same-index active={} capture={:#x}",
                        source,
                        activeIndex,
                        reinterpret_cast<uintptr_t>(GetCapture()));
            return std::nullopt;
        }
        if (! _menuBar)
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch {} no-menu-bar target={} active={}", source, targetIndex, activeIndex);
            return std::nullopt;
        }

        const auto items = _menuBar->GetItems();
        if (targetIndex >= items.size() || ! items[targetIndex].enabled)
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch {} disabled-or-out target={} active={} itemCount={} enabled={}",
                        source,
                        targetIndex,
                        activeIndex,
                        items.size(),
                        targetIndex < items.size() && items[targetIndex].enabled ? L"true" : L"false");
            return std::nullopt;
        }

        if (auto request = BuildRootSwitchRequest(targetIndex); request.has_value())
        {
            std::wstring_view targetLabel;
            if (_menuBar)
            {
                const std::span<const DxUi::MenuBarItem> currentItems = _menuBar->GetItems();
                if (targetIndex < currentItems.size())
                {
                    targetLabel = currentItems[targetIndex].text;
                }
            }
            Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch {} accepted from={} to={} label='{}'", source, activeIndex, targetIndex, targetLabel);
            _activePopupIndex            = targetIndex;
            _pendingHoverRootSwitchIndex = std::nullopt;
            ArmMismatchedLiveCursorHoverSuppression(targetIndex);
            return request;
        }

        Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch {} build-failed target={} active={}", source, targetIndex, activeIndex);
        return std::nullopt;
    }

    void PostPendingMenuBarHoverRootSwitch(std::optional<size_t> hoverIndex) noexcept
    {
        if (! _popupSessionActive || ! _menuBar)
        {
            _pendingHoverRootSwitchIndex.reset();
            return;
        }

        if (! hoverIndex.has_value())
        {
            _pendingHoverRootSwitchIndex.reset();
            if (_activePopupIndex.has_value())
            {
                SetActiveMenuBarRoot(_activePopupIndex.value(), true);
            }
            return;
        }

        if (_activePopupIndex.has_value() && hoverIndex.value() == _activePopupIndex.value())
        {
            _pendingHoverRootSwitchIndex.reset();
            SetActiveMenuBarRoot(hoverIndex.value(), true);
            return;
        }

        if (_pendingHoverRootSwitchIndex == hoverIndex)
        {
            return;
        }

        _pendingHoverRootSwitchIndex         = hoverIndex;
        const std::uintptr_t pendingSequence = ++_pendingHoverRootSwitchSequence;
        HWND target                          = GetCapture();
        if (! target || IsWindow(target) == FALSE)
        {
            target = _ownerWindow;
        }
        if (! target || IsWindow(target) == FALSE)
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu hover-switch no-target hover={} active={}",
                        hoverIndex.value(),
                        _activePopupIndex.value_or(static_cast<size_t>(-1)));
            _pendingHoverRootSwitchIndex = std::nullopt;
            if (_activePopupIndex.has_value())
            {
                SetActiveMenuBarRoot(_activePopupIndex.value(), true);
            }
            return;
        }

        if (! DxUi::ContextMenu::PostMenuBarHover(target, hoverIndex.value(), pendingSequence))
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu hover-switch post-failed target={:#x} hover={} active={}",
                        reinterpret_cast<uintptr_t>(target),
                        hoverIndex.value(),
                        _activePopupIndex.value_or(static_cast<size_t>(-1)));
            _pendingHoverRootSwitchIndex = std::nullopt;
            if (_activePopupIndex.has_value())
            {
                SetActiveMenuBarRoot(_activePopupIndex.value(), true);
            }
            return;
        }

        Debug::Info(L"RedSalamander::MenuTrace MainMenu hover-switch posted target={:#x} hover={} active={} capture={:#x}",
                    reinterpret_cast<uintptr_t>(target),
                    hoverIndex.value(),
                    _activePopupIndex.value_or(static_cast<size_t>(-1)),
                    reinterpret_cast<uintptr_t>(GetCapture()));
    }

    void OpenPopup(size_t index, POINT screenPoint, bool keyboardInvocation) noexcept
    {
        Debug::Info(L"RedSalamander::MenuTrace MainMenu open-popup begin index={} keyboard={} point=({}, {}) owner={:#x} host={:#x} capture={:#x}",
                    index,
                    keyboardInvocation ? L"true" : L"false",
                    screenPoint.x,
                    screenPoint.y,
                    reinterpret_cast<uintptr_t>(_ownerWindow),
                    reinterpret_cast<uintptr_t>(_hwnd.get()),
                    reinterpret_cast<uintptr_t>(GetCapture()));
        if (! _ownerWindow || ! g_mainMenuHandle || ! _menuBar)
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu open-popup rejected-missing-state owner={:#x} menu={:#x} hasMenuBar={}",
                        reinterpret_cast<uintptr_t>(_ownerWindow),
                        reinterpret_cast<uintptr_t>(g_mainMenuHandle),
                        _menuBar ? L"true" : L"false");
            return;
        }

        CaptureFocusRestoreTarget();
        const std::optional<size_t> rawIndex = ResolveRawMenuIndex(index);
        if (! rawIndex.has_value())
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu open-popup rejected-no-raw-index index={}", index);
            return;
        }

        const HMENU popupMenu = GetSubMenu(g_mainMenuHandle, static_cast<int>(rawIndex.value()));
        if (! popupMenu)
        {
            Debug::Info(L"RedSalamander::MenuTrace MainMenu open-popup rejected-no-popup index={} rawIndex={}", index, rawIndex.value());
            return;
        }

        OnInitMenuPopup(_ownerWindow, popupMenu);
        SyncMenuModel();
        SetActiveMenuBarRoot(index, true);

        const auto flyoutItems = ConvertHMenuToDxFlyoutItems(popupMenu);
        DxUi::ContextMenuSessionCallbacks sessionCallbacks{};
        sessionCallbacks.focusFirstNavigableItem    = keyboardInvocation;
        sessionCallbacks.ignoreInitialLeftButtonUp  = keyboardInvocation;
        sessionCallbacks.ignoreInitialRightButtonUp = keyboardInvocation;

        _popupSessionActive = true;
        _activePopupIndex   = index;
        _pendingHoverRootSwitchIndex.reset();
        ArmMismatchedLiveCursorHoverSuppression(index);
        const auto popupSessionState = wil::scope_exit([this]() noexcept
        {
            _popupSessionActive = false;
            _activePopupIndex.reset();
            _pendingHoverRootSwitchIndex.reset();
        });
        _menuBar->SetRetainSelectedIndexOnFocusLost(true);
        const auto selectedIndexRetention = wil::scope_exit([this]() noexcept
        {
            if (_menuBar)
            {
                _menuBar->SetRetainSelectedIndexOnFocusLost(false);
            }
        });

        sessionCallbacks.switchRootFromPointer = [this](POINT hoverScreenPoint) -> std::optional<DxUi::ContextMenuRootSwitchRequest>
        {
            if (ShouldSuppressMenuBarHoverAtScreenPoint(hoverScreenPoint))
            {
                Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch pointer suppressed stale point=({}, {}) active={} capture={:#x}",
                            hoverScreenPoint.x,
                            hoverScreenPoint.y,
                            _activePopupIndex.value_or(static_cast<size_t>(-1)),
                            reinterpret_cast<uintptr_t>(GetCapture()));
                return std::nullopt;
            }

            const std::optional<size_t> hitIndex = HitTestScreenPoint(hoverScreenPoint);
            if (! hitIndex.has_value())
            {
                Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch no-hit point=({}, {}) active={} capture={:#x}",
                            hoverScreenPoint.x,
                            hoverScreenPoint.y,
                            _activePopupIndex.value_or(static_cast<size_t>(-1)),
                            reinterpret_cast<uintptr_t>(GetCapture()));
                return std::nullopt;
            }

            return TryBuildRootSwitchFromVisualIndex(hitIndex.value(), L"pointer");
        };
        sessionCallbacks.switchRootFromDirection = [this](bool forward) -> std::optional<DxUi::ContextMenuRootSwitchRequest>
        {
            if (! _activePopupIndex.has_value())
            {
                return std::nullopt;
            }

            const size_t activeIndex              = _activePopupIndex.value();
            const std::optional<size_t> nextIndex = FindNextEnabledItem(activeIndex, forward);
            if (! nextIndex.has_value() || nextIndex.value() == activeIndex)
            {
                return std::nullopt;
            }

            return TryBuildRootSwitchFromVisualIndex(nextIndex.value(), L"keyboard");
        };
        sessionCallbacks.switchRootFromMenuBarHover = [this](size_t postedHoverIndex,
                                                             std::uintptr_t postedSequence) -> std::optional<DxUi::ContextMenuRootSwitchRequest>
        {
            const std::optional<size_t> hoverIndex = _pendingHoverRootSwitchIndex;
            if (! hoverIndex.has_value())
            {
                Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch menu-bar-hover no-pending posted={} sequence={} active={}",
                            postedHoverIndex,
                            postedSequence,
                            _activePopupIndex.value_or(static_cast<size_t>(-1)));
                return std::nullopt;
            }
            if (hoverIndex.value() != postedHoverIndex || postedSequence != _pendingHoverRootSwitchSequence)
            {
                Debug::Info(
                    L"RedSalamander::MenuTrace MainMenu root-switch menu-bar-hover stale-message posted={} sequence={} pending={} pendingSequence={} active={}",
                    postedHoverIndex,
                    postedSequence,
                    hoverIndex.value(),
                    _pendingHoverRootSwitchSequence,
                    _activePopupIndex.value_or(static_cast<size_t>(-1)));
                return std::nullopt;
            }

            _pendingHoverRootSwitchIndex.reset();

            const std::optional<size_t> currentHoverIndex = _menuBar ? _menuBar->GetHoveredIndex() : std::nullopt;
            if (currentHoverIndex != hoverIndex)
            {
                Debug::Info(L"RedSalamander::MenuTrace MainMenu root-switch menu-bar-hover stale pending={} currentHover={} active={}",
                            hoverIndex.value(),
                            currentHoverIndex.value_or(static_cast<size_t>(-1)),
                            _activePopupIndex.value_or(static_cast<size_t>(-1)));
                if (_activePopupIndex.has_value())
                {
                    SetActiveMenuBarRoot(_activePopupIndex.value(), true);
                }
                return std::nullopt;
            }

            return TryBuildRootSwitchFromVisualIndex(hoverIndex.value(), L"menu-bar-hover");
        };

        const auto result = DxUi::ContextMenu::Show(_ownerWindow, screenPoint, flyoutItems, MakeAppThemeDxPalette(_theme), sessionCallbacks);
        Debug::Info(L"RedSalamander::MenuTrace MainMenu open-popup end index={} result={} capture={:#x}",
                    index,
                    result.value_or(-1),
                    reinterpret_cast<uintptr_t>(GetCapture()));

        SyncMenuModel();
        if (g_menuBarTemporarilyShown && ! g_menuBarVisible)
        {
            DismissTemporaryBar();
        }
        else
        {
            static_cast<void>(RestoreFocusAfterMenuSession());
        }

        if (result.has_value())
        {
            PostMessageW(_ownerWindow, WM_COMMAND, MAKEWPARAM(static_cast<WORD>(result.value()), 0), 0);
        }
    }

    void DismissTemporaryBar() noexcept
    {
        if (! g_menuBarTemporarilyShown || g_menuBarVisible || ! _ownerWindow)
        {
            return;
        }

        g_menuBarTemporarilyShown = false;
        const bool restored       = RestoreFocusAfterMenuSession();
        SendMessageW(_ownerWindow, WM_SIZE, 0, 0);
        if (! restored)
        {
            if (const HWND folderWindow = g_hFolderWindow.load(std::memory_order_acquire); folderWindow && IsWindow(folderWindow) != FALSE)
            {
                SetFocus(folderWindow);
            }
            else if (IsWindow(_ownerWindow) != FALSE)
            {
                SetFocus(_ownerWindow);
            }
        }
        UpdateSelectedIndexSnapshot();
    }

    void ResetDestroyedWindowState() noexcept
    {
        _menuBar = nullptr;
        _selectedIndexSnapshot.store(-1, std::memory_order_release);
        _visualHighlightIndexSnapshot.store(-1, std::memory_order_release);
        _visualHighlightCountSnapshot.store(0, std::memory_order_release);
        _ownerWindow        = nullptr;
        _focusRestoreHwnd   = nullptr;
        _popupSessionActive = false;
        _activePopupIndex.reset();
        _pendingHoverRootSwitchIndex.reset();
        _suppressedMenuBarHoverPoint.reset();
    }

    void OnNcDestroy(HWND hwnd) noexcept
    {
        _host.Detach();
        ResetDestroyedWindowState();
        if (_hwnd.get() == hwnd)
        {
            static_cast<void>(_hwnd.release());
        }
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
    }

    static LRESULT CALLBACK WndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept
    {
        auto* self = reinterpret_cast<MainMenuBarHost*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
        if (message == WM_NCCREATE)
        {
            const auto* createStruct = reinterpret_cast<const CREATESTRUCTW*>(lParam);
            self                     = createStruct ? static_cast<MainMenuBarHost*>(createStruct->lpCreateParams) : nullptr;
            if (self)
            {
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
            }
        }

        if (self)
        {
            if (message == WM_MOUSELEAVE)
            {
                if (self->_popupSessionActive)
                {
                    self->PostPendingMenuBarHoverRootSwitch(std::nullopt);
                    self->ArmMenuBarHoverSuppressionAtCursor();
                }
                else
                {
                    self->_suppressedMenuBarHoverPoint.reset();
                }
            }
            else if (message == WM_MOUSEMOVE && self->ShouldSuppressMenuBarHoverAtPoint(hwnd, lParam))
            {
                return 0;
            }

            if (IsMainMenuTraceMessage(message))
            {
                const bool pointerMessage =
                    message == WM_MOUSEMOVE || message == WM_LBUTTONDOWN || message == WM_LBUTTONUP || message == WM_RBUTTONDOWN || message == WM_RBUTTONUP;
                POINT clientPoint{};
                POINT screenPoint{};
                std::optional<size_t> hitIndex;
                if (pointerMessage)
                {
                    clientPoint = POINT{static_cast<LONG>(static_cast<short>(LOWORD(static_cast<DWORD_PTR>(lParam)))),
                                        static_cast<LONG>(static_cast<short>(HIWORD(static_cast<DWORD_PTR>(lParam))))};
                    screenPoint = clientPoint;
                    static_cast<void>(ClientToScreen(hwnd, &screenPoint));
                    hitIndex = self->HitTestScreenPoint(screenPoint);
                }

                Debug::Info(
                    L"RedSalamander::MenuTrace MainMenu wndproc msg={} hwnd={:#x} capture={:#x} focus={:#x} client=({}, {}) screen=({}, {}) hit={} selected={} "
                    L"temporary={} visible={}",
                    MainMenuTraceMessageName(message),
                    reinterpret_cast<uintptr_t>(hwnd),
                    reinterpret_cast<uintptr_t>(GetCapture()),
                    reinterpret_cast<uintptr_t>(GetFocus()),
                    clientPoint.x,
                    clientPoint.y,
                    screenPoint.x,
                    screenPoint.y,
                    OptionalMenuIndexForTrace(hitIndex),
                    OptionalMenuIndexForTrace(self->GetSelectedIndex()),
                    g_menuBarTemporarilyShown ? L"true" : L"false",
                    g_menuBarVisible ? L"true" : L"false");
            }

            bool handled         = false;
            const LRESULT result = self->_host.HandleMessage(hwnd, message, wParam, lParam, handled);
            if (handled)
            {
                if (message == WM_NCDESTROY)
                {
                    self->OnNcDestroy(hwnd);
                }
                else
                {
                    self->UpdateSelectedIndexSnapshot();
                    if (message == WM_MOUSEMOVE)
                    {
                        self->PostPendingMenuBarHoverRootSwitch(self->_menuBar ? self->_menuBar->GetHoveredIndex() : std::nullopt);
                    }
                }
                if (message == WM_KILLFOCUS && g_menuBarTemporarilyShown && ! g_menuBarVisible && ! self->_popupSessionActive)
                {
                    self->DismissTemporaryBar();
                    return 0;
                }
                return result;
            }

            if (message == WM_KILLFOCUS && g_menuBarTemporarilyShown && ! g_menuBarVisible && ! self->_popupSessionActive)
            {
                self->DismissTemporaryBar();
                return 0;
            }
            if (message == WM_NCDESTROY)
            {
                self->OnNcDestroy(hwnd);
            }
        }

        return DefWindowProcW(hwnd, message, wParam, lParam);
    }

    void UpdateSelectedIndexSnapshot() noexcept
    {
        if (! _menuBar)
        {
            _selectedIndexSnapshot.store(-1, std::memory_order_release);
            _visualHighlightIndexSnapshot.store(-1, std::memory_order_release);
            _visualHighlightCountSnapshot.store(0, std::memory_order_release);
            return;
        }

        const std::optional<size_t> selectedIndex  = _menuBar->GetSelectedIndex();
        const std::optional<size_t> highlightIndex = _menuBar->GetVisualHighlightIndex();
        _selectedIndexSnapshot.store(selectedIndex.has_value() ? static_cast<int>(selectedIndex.value()) : -1, std::memory_order_release);
        _visualHighlightIndexSnapshot.store(highlightIndex.has_value() ? static_cast<int>(highlightIndex.value()) : -1, std::memory_order_release);
        _visualHighlightCountSnapshot.store(static_cast<int>(_menuBar->GetVisualHighlightCount()), std::memory_order_release);
    }

    void SetActiveMenuBarRoot(size_t index, bool repaintNow) noexcept
    {
        if (! _menuBar)
        {
            return;
        }

        _menuBar->SetSelectedIndex(index);
        UpdateSelectedIndexSnapshot();

        if (repaintNow && _hwnd && IsWindow(_hwnd.get()) != FALSE)
        {
            static_cast<void>(RedrawWindow(_hwnd.get(), nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW | RDW_NOCHILDREN));
            UpdateSelectedIndexSnapshot();
        }
    }

    HWND _ownerWindow = nullptr;
    AppTheme _theme{};
    DxUi::WindowHost _host;
    wil::unique_hwnd _hwnd;
    DxUi::MenuBar* _menuBar = nullptr;
    std::atomic<int> _selectedIndexSnapshot{-1};
    std::atomic<int> _visualHighlightIndexSnapshot{-1};
    std::atomic<int> _visualHighlightCountSnapshot{0};
    HWND _focusRestoreHwnd   = nullptr;
    bool _popupSessionActive = false;
    std::optional<size_t> _activePopupIndex;
    std::optional<size_t> _pendingHoverRootSwitchIndex;
    std::uintptr_t _pendingHoverRootSwitchSequence = 0u;
    std::optional<POINT> _suppressedMenuBarHoverPoint;
#ifdef ENABLE_TESTS
    // Self-test override for the live cursor used to arm stale-hover suppression. Lets the
    // menu-bar self-tests exercise the suppression deterministically with delivered messages
    // instead of warping the interactive user's real cursor (see ReadHoverSuppressionCursor).
    mutable std::mutex _debugMenuBarSuppressionCursorOverrideMutex;
    std::optional<POINT> _debugMenuBarSuppressionCursorOverride;
#endif
};

MainMenuBarHost* g_mainMenuBarHostPtr = nullptr;

[[nodiscard]] MainMenuBarHost& GetMainMenuBarHost() noexcept
{
    return *g_mainMenuBarHostPtr;
}

[[nodiscard]] bool ReloadLocalizedMainMenu(HWND hWnd, bool syncMenuBar) noexcept
{
    wil::unique_hmenu newMenu(Localization::LoadMenuResource(GetModuleHandleW(nullptr), IDC_REDSALAMANDER));
    if (! newMenu)
    {
        Debug::Warning(L"Failed to load localized main menu resource.");
        return false;
    }

    wil::unique_hmenu oldMenu;
    if (g_mainMenuHandle && g_mainMenuHandle != newMenu.get())
    {
        if (GetMenu(hWnd) == g_mainMenuHandle)
        {
            SetMenu(hWnd, nullptr);
            DrawMenuBar(hWnd);
        }
        oldMenu.reset(g_mainMenuHandle);
    }

    ResetMenuHandleCache();
    g_mainMenuHandle = newMenu.release();
    EnsureMenuHandles(hWnd);
    RebuildThemeMenuDynamicItems(hWnd);
    RebuildPluginsMenuDynamicItems(hWnd);

    if (syncMenuBar)
    {
        GetMainMenuBarHost().SyncMenuModel();
    }

    return true;
}

} // namespace

void PopulateShellNewTemplateMenuForFolderView(HMENU menu, HWND folderViewHwnd) noexcept
{
    FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
    if (folderViewHwnd == GetFolderWindow().GetFolderViewHwnd(FolderWindow::Pane::Left))
    {
        pane = FolderWindow::Pane::Left;
    }
    else if (folderViewHwnd == GetFolderWindow().GetFolderViewHwnd(FolderWindow::Pane::Right))
    {
        pane = FolderWindow::Pane::Right;
    }
    RebuildShellNewTemplateMenuDynamicItems(menu, pane);
}

#ifdef ENABLE_TESTS
[[nodiscard]] wchar_t DebugGetMainMenuIconGlyph(UINT menuCommandId) noexcept
{
    return GetMainMenuCommandIconGlyph(menuCommandId);
}

[[nodiscard]] HMENU DebugGetMainMenuModelHandle() noexcept
{
    return g_mainMenuHandle;
}

[[nodiscard]] bool DebugIsMainMenuBarSurfaceVisible(HWND mainWindow) noexcept
{
    const HWND menuBar = FindWindowExW(mainWindow, nullptr, L"RedSalamander.DxMainMenuBar", nullptr);
    return menuBar && IsWindowVisible(menuBar) != FALSE;
}

[[nodiscard]] int DebugGetMainMenuBarSelectedIndex() noexcept
{
    const std::optional<size_t> selectedIndex = GetMainMenuBarHost().GetSelectedIndex();
    return selectedIndex.has_value() ? static_cast<int>(selectedIndex.value()) : -1;
}

[[nodiscard]] int DebugGetMainMenuBarVisualHighlightCount() noexcept
{
    return static_cast<int>(GetMainMenuBarHost().GetVisualHighlightCount());
}

[[nodiscard]] int DebugGetMainMenuBarVisualHighlightIndex() noexcept
{
    const std::optional<size_t> highlightIndex = GetMainMenuBarHost().GetVisualHighlightIndex();
    return highlightIndex.has_value() ? static_cast<int>(highlightIndex.value()) : -1;
}

[[nodiscard]] uint64_t DebugGetMainMenuBarRenderCount() noexcept
{
    return GetMainMenuBarHost().GetRenderCount();
}

[[nodiscard]] bool DebugGetMainMenuBarItemLabel(size_t index, std::wstring& outText) noexcept
{
    return GetMainMenuBarHost().GetItemLabel(index, outText);
}

[[nodiscard]] bool DebugGetMainMenuBarItemSourceIndex(size_t index, size_t& outSourceIndex) noexcept
{
    return GetMainMenuBarHost().GetItemSourceIndex(index, outSourceIndex);
}

[[nodiscard]] bool DebugGetMainMenuBarItemScreenRect(HWND mainWindow, size_t index, RECT& rectPx) noexcept
{
    const HWND menuBar = FindWindowExW(mainWindow, nullptr, L"RedSalamander.DxMainMenuBar", nullptr);
    if (! menuBar || IsWindowVisible(menuBar) == FALSE)
    {
        return false;
    }

    return GetMainMenuBarHost().GetItemScreenRect(index, rectPx);
}

[[nodiscard]] bool DebugHitTestMainMenuBarScreenPoint(HWND mainWindow, POINT screenPoint, size_t& outIndex) noexcept
{
    outIndex           = 0u;
    const HWND menuBar = FindWindowExW(mainWindow, nullptr, L"RedSalamander.DxMainMenuBar", nullptr);
    if (! menuBar || IsWindowVisible(menuBar) == FALSE)
    {
        return false;
    }

    return GetMainMenuBarHost().HitTestItemScreenPoint(screenPoint, outIndex);
}

void DebugSetMainMenuBarHoverSuppressionCursorOverride(const std::optional<POINT>& screenPoint) noexcept
{
    GetMainMenuBarHost().DebugSetHoverSuppressionCursorOverride(screenPoint);
}
#endif

// Forward declarations of functions included in this code module:
std::optional<HWND> InitInstance(HINSTANCE, int);
LRESULT CALLBACK WndProc(HWND, UINT, WPARAM, LPARAM);
static void AdjustLayout(HWND hWnd);

namespace
{
ShortcutManager g_shortcutManager;

[[nodiscard]] std::filesystem::path GetDefaultFileSystemRoot() noexcept
{
    wchar_t buffer[MAX_PATH]{};
    const UINT bufferSize = static_cast<UINT>(std::size(buffer));
    const UINT length     = GetWindowsDirectoryW(buffer, bufferSize);
    if (length > 0 && length < bufferSize)
    {
        const std::filesystem::path root = std::filesystem::path(buffer).root_path();
        if (! root.empty())
        {
            return root;
        }
    }

    return std::filesystem::path(L"C:\\");
}

[[nodiscard]] bool LooksLikeUncPath(std::wstring_view text) noexcept
{
    return Common::Paths::ClassifyWindowsPath(text) == Common::Paths::WindowsPathClass::Unc;
}

[[nodiscard]] std::optional<std::wstring> TryGetUncShareRoot(std::wstring_view text) noexcept
{
    if (text.empty())
    {
        return std::nullopt;
    }

    std::wstring normalized(text);
    std::replace(normalized.begin(), normalized.end(), L'/', L'\\');

    if (normalized.rfind(L"\\\\", 0) != 0)
    {
        return std::nullopt;
    }

    const size_t serverStart = 2;
    const size_t serverEnd   = normalized.find(L'\\', serverStart);
    if (serverEnd == std::wstring::npos || serverEnd == serverStart)
    {
        return std::nullopt;
    }

    const size_t shareStart = serverEnd + 1;
    if (shareStart >= normalized.size())
    {
        return std::nullopt;
    }

    const size_t shareEnd = normalized.find(L'\\', shareStart);
    if (shareEnd == std::wstring::npos)
    {
        return normalized;
    }

    if (shareEnd <= shareStart)
    {
        return std::nullopt;
    }

    return normalized.substr(0, shareEnd);
}

[[nodiscard]] bool IsEditControl(HWND hwnd) noexcept
{
    if (! hwnd)
    {
        return false;
    }

    wchar_t className[64]{};
    const int length = GetClassNameW(hwnd, className, static_cast<int>(std::size(className)));
    if (length <= 0)
    {
        return false;
    }

    const std::wstring_view name(className, static_cast<size_t>(length));
    if (name == L"Edit")
    {
        return true;
    }

    if (name.rfind(L"RichEdit", 0) == 0 || name.rfind(L"RICHEDIT", 0) == 0)
    {
        return true;
    }

    return false;
}

[[nodiscard]] HRESULT ShowConnectNetworkDriveDialog(HWND ownerWindow, const std::optional<std::wstring>& remoteNameOpt) noexcept
{
    DWORD error = ERROR_SUCCESS;
    if (remoteNameOpt.has_value() && ! remoteNameOpt.value().empty())
    {
        std::wstring remoteName;
        remoteName = remoteNameOpt.value();
        std::replace(remoteName.begin(), remoteName.end(), L'/', L'\\');

        NETRESOURCEW netResource{};
        netResource.dwType = RESOURCETYPE_DISK;

        CONNECTDLGSTRUCTW dialog{};
        dialog.cbStructure       = sizeof(dialog);
        dialog.hwndOwner         = ownerWindow;
        dialog.lpConnRes         = &netResource;
        dialog.dwFlags           = CONNDLG_RO_PATH | CONNDLG_USE_MRU;
        netResource.lpRemoteName = remoteName.data();
        error                    = WNetConnectionDialog1W(&dialog);
    }
    else
    {
        error = WNetConnectionDialog(ownerWindow, RESOURCETYPE_DISK);
    }

    if (error == NO_ERROR)
    {
        return S_OK;
    }
    if (error == ERROR_CANCELLED)
    {
        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
    }

    Debug::Error(L"ShowConnectNetworkDriveDialog failed (err=0x{:08X}).", static_cast<unsigned long>(error));
    return HRESULT_FROM_WIN32(error);
}

[[nodiscard]] HRESULT ShowDisconnectNetworkDriveDialog(HWND ownerWindow,
                                                       const std::optional<std::wstring>& localNameOpt,
                                                       const std::optional<std::wstring>& remoteNameOpt) noexcept
{
    DISCDLGSTRUCTW dialog{};
    dialog.cbStructure = sizeof(dialog);
    dialog.hwndOwner   = ownerWindow;

    std::wstring localName;
    if (localNameOpt.has_value() && ! localNameOpt.value().empty())
    {
        localName = localNameOpt.value();
        std::replace(localName.begin(), localName.end(), L'/', L'\\');
        dialog.lpLocalName = localName.data();
    }

    std::wstring remoteName;
    if (remoteNameOpt.has_value() && ! remoteNameOpt.value().empty())
    {
        remoteName = remoteNameOpt.value();
        std::replace(remoteName.begin(), remoteName.end(), L'/', L'\\');
        dialog.lpRemoteName = remoteName.data();
    }

    DWORD error = 0;
    if (dialog.lpLocalName || dialog.lpRemoteName)
    {
        error = WNetDisconnectDialog1W(&dialog);
    }
    else
    {
        error = WNetDisconnectDialog(ownerWindow, RESOURCETYPE_DISK);
    }

    if (error == NO_ERROR)
    {
        return S_OK;
    }
    if (error == ERROR_CANCELLED)
    {
        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
    }

    Debug::Error(L"WNetDisconnectDialog1W failed (err=0x{:08X}).", static_cast<unsigned long>(error));
    return HRESULT_FROM_WIN32(error);
}

[[nodiscard]] bool IsEditControlFocused() noexcept
{
    return IsEditControl(GetFocus());
}

[[nodiscard]] uint32_t GetCurrentShortcutModifiers() noexcept
{
    uint32_t modifiers = 0;

    if ((GetKeyState(VK_CONTROL) & 0x8000) != 0)
    {
        modifiers |= ShortcutManager::kModCtrl;
    }

    if ((GetKeyState(VK_MENU) & 0x8000) != 0)
    {
        modifiers |= ShortcutManager::kModAlt;
    }

    if ((GetKeyState(VK_SHIFT) & 0x8000) != 0)
    {
        modifiers |= ShortcutManager::kModShift;
    }

    return modifiers;
}

void ReloadShortcutsFromSettings()
{
    // The canonical settings document omits factory-default shortcuts. Rebuild
    // that effective runtime state before refreshing consumers; absence on disk
    // means defaults, while explicit unassigned sentinels suppress individual
    // default chords.
    ShortcutDefaults::EnsureShortcutsInitialized(g_settings);
    g_shortcutManager.Load(g_settings.shortcuts.value());
    if (g_hFolderWindow.load(std::memory_order_acquire))
    {
        GetFolderWindow().SetShortcutManager(&g_shortcutManager);
    }
}

[[nodiscard]] bool SendKeyToFocusedFolderView(uint32_t vk) noexcept
{
    if (! g_hFolderWindow.load(std::memory_order_acquire))
    {
        return false;
    }

    const HWND folderView = GetFolderWindow().GetFocusedFolderViewHwnd();
    if (! folderView)
    {
        return false;
    }

    SendMessageW(folderView, WM_KEYDOWN, static_cast<WPARAM>(vk), 0);
    return true;
}

[[nodiscard]] bool SendKeyToFolderView(FolderWindow::Pane pane, uint32_t vk) noexcept
{
    if (! g_hFolderWindow.load(std::memory_order_acquire))
    {
        return false;
    }

    const HWND folderView = GetFolderWindow().GetFolderViewHwnd(pane);
    if (! folderView)
    {
        return false;
    }

    SendMessageW(folderView, WM_KEYDOWN, static_cast<WPARAM>(vk), 0);
    return true;
}

[[nodiscard]] bool SendCommandToFolderView(FolderWindow::Pane pane, uint32_t commandId) noexcept
{
    if (! g_hFolderWindow.load(std::memory_order_acquire))
    {
        return false;
    }

    const HWND folderView = GetFolderWindow().GetFolderViewHwnd(pane);
    if (! folderView)
    {
        return false;
    }

    SendMessageW(folderView, WM_COMMAND, MAKEWPARAM(static_cast<WORD>(commandId), 0), 0);
    return true;
}

void ShowCommandNotImplementedMessage(HWND ownerWindow, std::wstring_view commandId) noexcept
{
    if (commandId.empty())
    {
        return;
    }

    commandId = CanonicalizeCommandId(commandId);

    std::wstring displayName;
    const std::optional<unsigned int> displayNameIdOpt = TryGetCommandDisplayNameStringId(commandId);
    if (displayNameIdOpt.has_value())
    {
        displayName = LoadStringResource(nullptr, displayNameIdOpt.value());
    }
    if (displayName.empty())
    {
        displayName = std::wstring(commandId);
    }

    const std::wstring text    = FormatStringResource(nullptr, IDS_FMT_CMD_NOT_IMPLEMENTED, displayName);
    const std::wstring caption = LoadStringResource(nullptr, IDS_CAPTION_NOT_IMPLEMENTED);

    HostAlertRequest request{};
    request.sizeBytes    = sizeof(request);
    request.scope        = (ownerWindow && IsWindow(ownerWindow)) ? HOST_ALERT_SCOPE_WINDOW : HOST_ALERT_SCOPE_APPLICATION;
    request.modality     = HOST_ALERT_MODELESS;
    request.severity     = HOST_ALERT_INFO;
    request.targetWindow = (request.scope == HOST_ALERT_SCOPE_WINDOW) ? ownerWindow : nullptr;
    request.title        = caption.c_str();
    request.message      = text.c_str();
    request.closable     = TRUE;
    static_cast<void>(HostShowAlert(request));
}

[[nodiscard]] bool ExecuteCommandById(HWND ownerWindow, std::wstring_view commandId, RedSalamander::Ui::CommandInvocationSource source) noexcept
{
    if (commandId.empty())
    {
        return false;
    }

    const std::wstring_view originalCommandId = commandId;
    std::optional<std::wstring_view> themeId;
    {
        constexpr std::wstring_view kThemeSelectPrefix = L"cmd/app/theme/select/";
        if (originalCommandId.starts_with(kThemeSelectPrefix) && originalCommandId.size() > kThemeSelectPrefix.size())
        {
            themeId = originalCommandId.substr(kThemeSelectPrefix.size());
        }
    }

    std::optional<std::wstring_view> viewerActionId;
    {
        constexpr std::wstring_view kViewWithPrefix = L"cmd/pane/viewWith/";
        if (originalCommandId.starts_with(kViewWithPrefix) && originalCommandId.size() > kViewWithPrefix.size())
        {
            viewerActionId = originalCommandId.substr(kViewWithPrefix.size());
        }
    }

    std::optional<std::wstring_view> editorActionId;
    {
        constexpr std::wstring_view kEditWithPrefix = L"cmd/pane/editWith/";
        if (originalCommandId.starts_with(kEditWithPrefix) && originalCommandId.size() > kEditWithPrefix.size())
        {
            editorActionId = originalCommandId.substr(kEditWithPrefix.size());
        }
    }

    std::optional<std::wstring_view> userMenuActionId;
    {
        constexpr std::wstring_view kUserMenuPrefix = L"cmd/pane/userMenu/";
        if (originalCommandId.starts_with(kUserMenuPrefix) && originalCommandId.size() > kUserMenuPrefix.size())
        {
            userMenuActionId = originalCommandId.substr(kUserMenuPrefix.size());
        }
    }

    std::optional<std::wstring_view> shellNewTemplateId;
    {
        constexpr std::wstring_view kShellNewTemplatePrefix = L"cmd/pane/newFromShellTemplate/";
        if (originalCommandId.starts_with(kShellNewTemplatePrefix) && originalCommandId.size() > kShellNewTemplatePrefix.size())
        {
            shellNewTemplateId = originalCommandId.substr(kShellNewTemplatePrefix.size());
        }
    }

    std::optional<wchar_t> driveRootLetter;
    {
        constexpr std::wstring_view kGoDriveRootPrefix = L"cmd/pane/goDriveRoot/";
        if (originalCommandId.starts_with(kGoDriveRootPrefix) && originalCommandId.size() > kGoDriveRootPrefix.size())
        {
            const wchar_t rawLetter = originalCommandId[kGoDriveRootPrefix.size()];
            if (std::iswalpha(static_cast<wint_t>(rawLetter)) != 0)
            {
                const wchar_t upper = static_cast<wchar_t>(std::towupper(static_cast<wint_t>(rawLetter)));
                if (upper >= L'A' && upper <= L'Z')
                {
                    driveRootLetter = upper;
                }
            }
        }
    }

    std::optional<int> hotPathSlotIndex;
    {
        constexpr std::wstring_view kHotPathPrefix    = L"cmd/pane/hotPath/";
        constexpr std::wstring_view kSetHotPathPrefix = L"cmd/pane/setHotPath/";
        std::wstring_view suffix;
        if (originalCommandId.starts_with(kHotPathPrefix) && originalCommandId.size() > kHotPathPrefix.size())
        {
            suffix = originalCommandId.substr(kHotPathPrefix.size());
        }
        else if (originalCommandId.starts_with(kSetHotPathPrefix) && originalCommandId.size() > kSetHotPathPrefix.size())
        {
            suffix = originalCommandId.substr(kSetHotPathPrefix.size());
        }

        if (! suffix.empty())
        {
            const wchar_t digit = suffix[0];
            if (digit >= L'1' && digit <= L'9')
            {
                hotPathSlotIndex = static_cast<int>(digit - L'1');
            }
            else if (digit == L'0')
            {
                hotPathSlotIndex = 9;
            }
        }
    }

    commandId = CanonicalizeCommandId(commandId);
    if (ShortcutIds::IsUnassignedCommandId(commandId))
    {
        return true;
    }

    const CommandInfo* runtimeCommand = FindCommandInfo(commandId);
    CommandRuntimeState runtimeState{};
    if (! ResolveCommandRuntimeStateFromWindow(
            ownerWindow, GetFocus(), commandId, runtimeCommand != nullptr ? runtimeCommand->stateSource : CommandStateSource::LegacyHost, runtimeState) ||
        ! runtimeState.enabled)
    {
        return false;
    }

    if (commandId == L"cmd/app/commandPalette")
    {
        if (! g_settings.shortcuts.has_value())
        {
            return false;
        }
        const HWND focused = GetFocus();
        const bool terminalContext =
            IsFloatingTerminalInputTarget(focused) || (g_hFolderWindow.load(std::memory_order_acquire) && GetFolderWindow().IsTerminalInputTarget(focused));
        const HWND paletteOwner = GetFloatingTerminalWindowHandle() != nullptr && GetAncestor(focused, GA_ROOT) == GetFloatingTerminalWindowHandle()
                                      ? GetFloatingTerminalWindowHandle()
                                      : ownerWindow;
        ShowCommandPaletteWindow(paletteOwner, g_settings.shortcuts.value(), terminalContext, ResolveConfiguredTheme());
        return true;
    }

    if (commandId == L"cmd/app/openSettingsFile")
    {
        Common::Settings::Settings settingsToCreate = g_settings;
        settingsToCreate.monitor.reset();
        std::filesystem::path settingsPath;
        const HRESULT hr = SettingsFileLauncher::Open(ownerWindow, kAppId, settingsToCreate, settingsPath);
        if (FAILED(hr))
        {
            Debug::Error(L"Open Settings File failed for '{}': 0x{:08X}.", settingsPath.wstring(), static_cast<unsigned long>(hr));
            const std::wstring message =
                FormatStringResource(nullptr, IDS_FMT_PREFS_OPEN_SETTINGS_FILE_FAILED, settingsPath.wstring(), static_cast<unsigned long>(hr));
            const std::wstring caption = LoadStringResource(nullptr, IDS_CAPTION_ERROR);
            static_cast<void>(MessageBoxW(ownerWindow, message.c_str(), caption.c_str(), MB_OK | MB_ICONERROR));
        }
        return true;
    }

    if (commandId == L"cmd/app/systemMenu")
    {
        const HWND focusedRoot = GetAncestor(GetFocus(), GA_ROOT);
        const HWND target      = focusedRoot == GetFloatingTerminalWindowHandle() ? focusedRoot : ownerWindow;
        SendMessageW(target, WM_SYSCOMMAND, SC_KEYMENU, static_cast<LPARAM>(L' '));
        return true;
    }

    if (commandId == L"cmd/terminal/openFloatingWindow")
    {
        std::optional<FloatingTerminalOpenRequest> request = GetActiveFloatingTerminalRequest();
        if (! request.has_value() && g_hFolderWindow.load(std::memory_order_acquire))
        {
            const std::optional<std::filesystem::path> path = GetFolderWindow().GetActiveTerminalLaunchPath();
            if (path.has_value())
            {
                request = FloatingTerminalOpenRequest{.profileId = L"builtin/terminal", .providerId = L"builtin/file-system", .canonicalPath = path->wstring()};
            }
        }
        return request.has_value() && SUCCEEDED(ShowFloatingTerminalWindow(ownerWindow, g_settings, request.value(), ResolveConfiguredTheme()));
    }

    if (commandId.starts_with(L"cmd/terminal/") || commandId == L"cmd/pane/focus/left" || commandId == L"cmd/pane/focus/right" ||
        commandId == L"cmd/pane/switchPaneFocus" || commandId == L"cmd/pane/resizeSplitter/left" || commandId == L"cmd/pane/resizeSplitter/right")
    {
        const HWND focused = GetFocus();
        if (IsFloatingTerminalInputTarget(focused) || GetAncestor(focused, GA_ROOT) == GetFloatingTerminalWindowHandle())
        {
            return ExecuteFloatingTerminalCommand(commandId);
        }
        return g_hFolderWindow.load(std::memory_order_acquire) && GetFolderWindow().ExecuteTerminalHostCommand(commandId);
    }

    if (commandId == L"cmd/app/theme/select" && themeId.has_value())
    {
        if (source == RedSalamander::Ui::CommandInvocationSource::FunctionBarPointer)
        {
            SelectThemeTarget(ownerWindow, themeId.value(), source);
        }
        else
        {
            ApplyThemeId(ownerWindow, themeId.value());
        }
        return true;
    }

    if (commandId == L"cmd/app/theme/selectNext" &&
        (source == RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut || source == RedSalamander::Ui::CommandInvocationSource::FunctionBarPointer ||
         source == RedSalamander::Ui::CommandInvocationSource::SelfTest))
    {
        SelectAdjacentTheme(ownerWindow, 1, source);
        return true;
    }

    if (commandId == L"cmd/app/theme/selectPrev" &&
        (source == RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut || source == RedSalamander::Ui::CommandInvocationSource::FunctionBarPointer ||
         source == RedSalamander::Ui::CommandInvocationSource::SelfTest))
    {
        SelectAdjacentTheme(ownerWindow, -1, source);
        return true;
    }

    if (commandId == L"cmd/pane/menu")
    {
        SendMessageW(ownerWindow, WM_SYSCOMMAND, SC_KEYMENU, 0);
        return true;
    }

    if (commandId == L"cmd/pane/focusAddressBar")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandFocusAddressBar(pane);
        return true;
    }

    if (commandId == L"cmd/pane/historyBack")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandHistoryBack(pane);
        return true;
    }

    if (commandId == L"cmd/pane/historyForward")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandHistoryForward(pane);
        return true;
    }

    if (commandId == L"cmd/pane/setPathFromOtherPane")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandSetPathFromOtherPane(pane);
        return true;
    }

    if (commandId == L"cmd/pane/goRootDirectory")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandGoRootDirectory(pane);
        return true;
    }

    if (commandId == L"cmd/pane/upOneDirectory")
    {
        return SendKeyToFocusedFolderView(VK_BACK);
    }
    if (commandId == L"cmd/pane/switchPaneFocus")
    {
        return SendKeyToFocusedFolderView(VK_TAB);
    }
    if (commandId == L"cmd/pane/selection/unselectAll")
    {
        return SendKeyToFocusedFolderView(VK_ESCAPE);
    }
    if (commandId == L"cmd/pane/zoomPanel")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().ToggleZoomPanel(pane);
        return true;
    }
    if (commandId == L"cmd/pane/viewOptions/toggleStatusBar")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
        const bool visible            = GetFolderWindow().GetStatusBarVisible(pane);
        GetFolderWindow().SetStatusBarVisible(pane, ! visible);
        UpdatePaneMenuChecks();
        return true;
    }
    if (commandId == L"cmd/pane/viewOptions/toggleFileExtensions")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
        const bool visible            = GetFolderWindow().GetFileExtensionsVisible(pane);
        GetFolderWindow().SetFileExtensionsVisible(pane, ! visible);
        UpdatePaneMenuChecks();
        return true;
    }
    if (commandId == L"cmd/pane/viewOptions/toggleNavigationBar")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
        const bool visible            = GetFolderWindow().GetNavigationBarVisible(pane);
        GetFolderWindow().SetNavigationBarVisible(pane, ! visible);
        UpdatePaneMenuChecks();
        return true;
    }
    if (commandId == L"cmd/pane/viewOptions/toggleThumbnails")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
        GetFolderWindow().SetDisplayMode(pane, FolderView::DisplayMode::Thumbnails);
        UpdatePaneMenuChecks();
        return true;
    }
    if (commandId == L"cmd/pane/viewOptions/togglePreviewPane")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
        GetFolderWindow().TogglePreviewPane(pane);
        UpdatePaneMenuChecks();
        return true;
    }
    if (commandId == L"cmd/pane/viewOptions/toggleFilterBar")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
        const bool visible            = GetFolderWindow().GetFilterBarVisible(pane);
        GetFolderWindow().SetFilterBarVisible(pane, ! visible);
        UpdatePaneMenuChecks();
        return true;
    }
    if (commandId == L"cmd/pane/viewWith" && viewerActionId.has_value())
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandViewWith(pane, viewerActionId.value());
        return true;
    }
    if (commandId == L"cmd/pane/editWith" && editorActionId.has_value())
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandEditWith(pane, editorActionId.value());
        return true;
    }
    if (commandId == L"cmd/pane/userMenu" && userMenuActionId.has_value())
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandUserMenu(pane, userMenuActionId.value());
        return true;
    }
    if (commandId == L"cmd/pane/newFromShellTemplate")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandNewFromShellTemplate(pane, shellNewTemplateId.value_or(std::wstring_view{}));
        return true;
    }
    if (commandId == L"cmd/pane/filter")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandFilter(pane);
        return true;
    }
    if (commandId == L"cmd/pane/refresh")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandRefresh(pane);
        return true;
    }
    if (commandId == L"cmd/pane/bringFilenameToCommandLine" || commandId == L"cmd/pane/bringFullPathToTerminal")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }
        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().CommandInsertFocusedPathInTerminal(pane, commandId == L"cmd/pane/bringFullPathToTerminal");
        return true;
    }
    if (commandId == L"cmd/pane/executeOpen")
    {
        return SendKeyToFocusedFolderView(VK_RETURN);
    }
    if (commandId == L"cmd/pane/selectCalculateDirectorySizeNext")
    {
        return SendKeyToFocusedFolderView(VK_SPACE);
    }
    if (commandId == L"cmd/pane/selectNext")
    {
        return SendKeyToFocusedFolderView(VK_INSERT);
    }
    if (commandId == L"cmd/pane/moveToRecycleBin")
    {
        return SendKeyToFocusedFolderView(VK_DELETE);
    }

    if (commandId == L"cmd/pane/goDriveRoot")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire))
        {
            return false;
        }

        wchar_t driveLetter = 0;
        if (driveRootLetter.has_value())
        {
            driveLetter = driveRootLetter.value();
        }
        else
        {
            driveLetter = L'\0';
        }

        if (driveLetter == 0)
        {
            const std::filesystem::path defaultRoot = GetDefaultFileSystemRoot();
            GetFolderWindow().SetFolderPath(GetFolderWindow().GetFocusedPane(), defaultRoot);
            return true;
        }

        std::wstring driveRoot;
        driveRoot.push_back(driveLetter);
        driveRoot.append(L":\\");

        const UINT driveType = GetDriveTypeW(driveRoot.c_str());
        if (driveType == DRIVE_NO_ROOT_DIR)
        {
            return true;
        }

        const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
        GetFolderWindow().SetActivePane(pane);
        GetFolderWindow().SetFolderPath(pane, std::filesystem::path(driveRoot));
        return true;
    }

    if (commandId == L"cmd/pane/hotPath")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire) || ! hotPathSlotIndex.has_value())
        {
            return true;
        }

        const int slotIdx = hotPathSlotIndex.value();
        if (g_settings.hotPaths.has_value())
        {
            const auto& slots = g_settings.hotPaths.value().slots;
            if (slotIdx >= 0 && slotIdx < static_cast<int>(slots.size()) && slots[static_cast<size_t>(slotIdx)].has_value())
            {
                const auto& slot = slots[static_cast<size_t>(slotIdx)].value();
                if (! slot.path.empty())
                {
                    const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
                    GetFolderWindow().SetActivePane(pane);
                    GetFolderWindow().SetFolderPath(pane, std::filesystem::path(slot.path));
                }
            }
        }
        return true;
    }

    if (commandId == L"cmd/pane/setHotPath")
    {
        if (! g_hFolderWindow.load(std::memory_order_acquire) || ! hotPathSlotIndex.has_value())
        {
            return true;
        }

        const int slotIdx                                      = hotPathSlotIndex.value();
        const FolderWindow::Pane pane                          = GetFolderWindow().GetFocusedPane();
        const std::optional<std::filesystem::path> currentPath = GetFolderWindow().GetCurrentPath(pane);
        if (! currentPath.has_value() || currentPath.value().empty())
        {
            return true;
        }

        const std::wstring newPath = currentPath.value().wstring();

        // Check if slot is occupied and ask for confirmation.
        if (g_settings.hotPaths.has_value())
        {
            const auto& slots = g_settings.hotPaths.value().slots;
            if (slotIdx >= 0 && slotIdx < static_cast<int>(slots.size()) && slots[static_cast<size_t>(slotIdx)].has_value())
            {
                const auto& existingSlot = slots[static_cast<size_t>(slotIdx)].value();
                if (! existingSlot.path.empty())
                {
                    const wchar_t digitChar    = (slotIdx < 9) ? static_cast<wchar_t>(L'1' + slotIdx) : L'0';
                    const std::wstring title   = LoadStringResource(nullptr, IDS_HOT_PATH_CONFIRM_TITLE);
                    const std::wstring message = FormatStringResource(nullptr, IDS_HOT_PATH_CONFIRM_REPLACE, digitChar, existingSlot.path);

                    const int result = MessageBoxCenteredText(ownerWindow, message, title, MB_YESNO | MB_ICONQUESTION);
                    if (result != IDYES)
                    {
                        return true;
                    }
                }
            }
        }

        // Assign the slot.
        if (! g_settings.hotPaths.has_value())
        {
            g_settings.hotPaths = Common::Settings::HotPathsSettings{};
        }

        Common::Settings::HotPathSlot slot{};
        if (slotIdx >= 0 && slotIdx < static_cast<int>(g_settings.hotPaths.value().slots.size()) &&
            g_settings.hotPaths.value().slots[static_cast<size_t>(slotIdx)].has_value())
        {
            slot = g_settings.hotPaths.value().slots[static_cast<size_t>(slotIdx)].value();
        }
        slot.path                                                       = newPath;
        g_settings.hotPaths.value().slots[static_cast<size_t>(slotIdx)] = std::move(slot);

        static_cast<void>(SettingsHotReload::SaveSettingsAndSchema(kAppId, g_settings));

        // Optionally open the prefs page.
        if (g_settings.hotPaths.value().openPrefsOnAssign)
        {
            const AppTheme theme = ResolveConfiguredTheme();
            static_cast<void>(ShowPreferencesDialogHotPaths(ownerWindow, kAppId, g_settings, theme));
            GetFolderWindow().ResyncNavigationShellFromFolderView(GetFolderWindow().GetActivePane());
        }
        return true;
    }

    if (commandId == L"cmd/pane/hotPaths")
    {
        const AppTheme theme = ResolveConfiguredTheme();
        static_cast<void>(ShowPreferencesDialogHotPaths(ownerWindow, kAppId, g_settings, theme));
        GetFolderWindow().ResyncNavigationShellFromFolderView(GetFolderWindow().GetActivePane());
        return true;
    }

    const std::optional<unsigned int> wmCommandOpt = TryGetWmCommandId(commandId);
    if (wmCommandOpt.has_value())
    {
        const WPARAM wp = MAKEWPARAM(static_cast<WORD>(wmCommandOpt.value()), 0);
        SendMessageW(ownerWindow, WM_COMMAND, wp, 0);
        return true;
    }

    ShowCommandNotImplementedMessage(ownerWindow, commandId);
    return true;
}

[[nodiscard]] bool DispatchShortcutCommand(HWND ownerWindow, std::wstring_view commandId, RedSalamander::Ui::CommandInvocationSource source) noexcept
{
    return ExecuteCommandById(ownerWindow, commandId, source);
}

LRESULT OnFunctionBarInvoke(HWND ownerWindow, WPARAM wParam, LPARAM lParam) noexcept
{
    const uint32_t vk        = static_cast<uint32_t>(wParam);
    const uint32_t modifiers = static_cast<uint32_t>(lParam) & 0x7u;

    CancelFunctionBarPressedKeyClearTimer(ownerWindow);
    SetFunctionBarPressedKeyState(vk);
    ScheduleFunctionBarPressedKeyClear(ownerWindow, vk);

    const std::optional<std::wstring_view> commandOpt = g_shortcutManager.FindFunctionBarCommand(vk, modifiers);
    if (! commandOpt.has_value())
    {
        return 0;
    }

    static_cast<void>(DispatchShortcutCommand(ownerWindow, commandOpt.value(), RedSalamander::Ui::CommandInvocationSource::FunctionBarPointer));
    return 0;
}

[[nodiscard]] bool TryHandleShortcutKeyDown(HWND ownerWindow, const MSG& msg) noexcept
{
    if (msg.message != WM_KEYDOWN && msg.message != WM_SYSKEYDOWN)
    {
        return false;
    }

    const uint32_t vk = static_cast<uint32_t>(msg.wParam);
    if (vk < VK_F1 || vk > VK_F12)
    {
        return false;
    }

    CancelFunctionBarPressedKeyClearTimer(ownerWindow);
    SetFunctionBarPressedKeyState(vk);
    ScheduleFunctionBarPressedKeyClear(ownerWindow, vk);

    const uint32_t modifiers = GetCurrentShortcutModifiers();

    const std::optional<std::wstring_view> commandOpt = g_shortcutManager.FindFunctionBarCommand(vk, modifiers);
    if (! commandOpt.has_value())
    {
        // Consume unbound function keys so the focused control and static accelerator table
        // do not apply a hard-coded behavior when shortcuts are reconfigured.
        return true;
    }

    return DispatchShortcutCommand(ownerWindow, commandOpt.value(), RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut);
}

[[nodiscard]] bool TryHandleApplicationShortcutKeyDown(HWND ownerWindow, const MSG& msg) noexcept
{
    if (msg.message != WM_KEYDOWN && msg.message != WM_SYSKEYDOWN)
    {
        return false;
    }
    const auto command = g_shortcutManager.FindApplicationCommand(static_cast<uint32_t>(msg.wParam),
                                                                  GetCurrentShortcutModifiers(),
                                                                  Common::Keyboard::ScanCodeFromKeyMessageLParam(msg.lParam),
                                                                  Common::Keyboard::IsExtendedKeyMessageLParam(msg.lParam));
    if (! command.has_value())
    {
        return false;
    }
    if (ShortcutIds::IsUnassignedCommandId(command.value()))
    {
        return true;
    }
    if (ShortcutIds::IsPassThroughCommandId(command.value()))
    {
        return false;
    }
    return DispatchShortcutCommand(ownerWindow, command.value(), RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut);
}

struct ConsumedTerminalKey final
{
    uint32_t virtualKey = 0u;
    uint16_t scanCode   = 0u;
    bool extended       = false;
    bool systemKey      = false;
};

std::optional<ConsumedTerminalKey> g_consumedTerminalKey;

void RememberConsumedTerminalKey(const MSG& msg) noexcept
{
    g_consumedTerminalKey = ConsumedTerminalKey{
        .virtualKey = static_cast<uint32_t>(msg.wParam),
        .scanCode   = Common::Keyboard::ScanCodeFromKeyMessageLParam(msg.lParam),
        .extended   = Common::Keyboard::IsExtendedKeyMessageLParam(msg.lParam),
        .systemKey  = msg.message == WM_SYSKEYDOWN,
    };
}

[[nodiscard]] bool TryConsumeTerminalKeyUp(const MSG& msg) noexcept
{
    if (! g_consumedTerminalKey.has_value() || (msg.message != WM_KEYUP && msg.message != WM_SYSKEYUP))
    {
        return false;
    }
    const ConsumedTerminalKey key = g_consumedTerminalKey.value();
    if (key.virtualKey != static_cast<uint32_t>(msg.wParam) || key.scanCode != Common::Keyboard::ScanCodeFromKeyMessageLParam(msg.lParam) ||
        key.extended != Common::Keyboard::IsExtendedKeyMessageLParam(msg.lParam) || key.systemKey != (msg.message == WM_SYSKEYUP))
    {
        return false;
    }
    g_consumedTerminalKey.reset();
    return true;
}

[[nodiscard]] bool TryHandleTerminalShortcutKeyDown(HWND ownerWindow, HWND terminalTarget, const MSG& msg) noexcept
{
    if (msg.message != WM_KEYDOWN && msg.message != WM_SYSKEYDOWN)
    {
        return false;
    }

    const uint32_t virtualKey                = static_cast<uint32_t>(msg.wParam);
    const uint32_t modifiers                 = GetCurrentShortcutModifiers();
    std::optional<std::wstring_view> command = g_shortcutManager.FindTerminalCommand(
        virtualKey, modifiers, Common::Keyboard::ScanCodeFromKeyMessageLParam(msg.lParam), Common::Keyboard::IsExtendedKeyMessageLParam(msg.lParam));
    if (command.has_value() && ShortcutIds::IsPassThroughCommandId(command.value()))
    {
        return false;
    }
    if (command.has_value() && ShortcutIds::IsUnassignedCommandId(command.value()))
    {
        RememberConsumedTerminalKey(msg);
        return true;
    }
    if (! command.has_value())
    {
        command = g_shortcutManager.FindApplicationCommand(
            virtualKey, modifiers, Common::Keyboard::ScanCodeFromKeyMessageLParam(msg.lParam), Common::Keyboard::IsExtendedKeyMessageLParam(msg.lParam));
    }
    if (! command.has_value())
    {
        command = g_shortcutManager.FindFunctionBarCommand(virtualKey, modifiers);
    }
    if (! command.has_value())
    {
        return false;
    }

    TerminalShortcutRoute route = TerminalShortcutRoute::PassThrough;
    const HRESULT routeHr       = IsFloatingTerminalInputTarget(terminalTarget)
                                      ? RouteFloatingTerminalShortcut(terminalTarget, command.value(), msg, modifiers, route)
                                      : GetFolderWindow().RouteTerminalShortcut(terminalTarget, command.value(), msg, modifiers, route);
    if (FAILED(routeHr))
    {
        return false;
    }
    if (route == TerminalShortcutRoute::PassThrough)
    {
        return false;
    }

    if (route == TerminalShortcutRoute::InvokeHostCommand)
    {
        if (! DispatchShortcutCommand(ownerWindow, command.value(), RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut))
        {
            return false;
        }
    }
    RememberConsumedTerminalKey(msg);
    return true;
}

[[nodiscard]] bool TryHandleFolderViewShortcutKeyDown(HWND ownerWindow, const MSG& msg) noexcept
{
    if (msg.message != WM_KEYDOWN && msg.message != WM_SYSKEYDOWN)
    {
        return false;
    }

    const HWND folderWindow = g_hFolderWindow.load(std::memory_order_acquire);
    if (! folderWindow)
    {
        return false;
    }

    const uint32_t vk        = static_cast<uint32_t>(msg.wParam);
    const uint32_t modifiers = GetCurrentShortcutModifiers();

    const bool folderViewFocused = (GetFolderWindow().GetFocusedFolderViewHwnd() != nullptr);
    if (! folderViewFocused)
    {
        // Avoid stealing NavigationView keyboard traversal and text entry, but allow modified chords
        // (Ctrl/Alt/Shift) to execute settings-backed FolderWindow commands when focus is inside the FolderWindow.
        if (modifiers == 0u || vk == static_cast<uint32_t>(VK_TAB))
        {
            return false;
        }

        const HWND focus = GetFocus();
        if (! focus || (focus != folderWindow && ! IsChild(folderWindow, focus)))
        {
            return false;
        }
    }

    const std::optional<std::wstring_view> commandOpt = g_shortcutManager.FindFolderViewCommand(
        vk, modifiers, Common::Keyboard::ScanCodeFromKeyMessageLParam(msg.lParam), Common::Keyboard::IsExtendedKeyMessageLParam(msg.lParam));
    if (! commandOpt.has_value())
    {
        return false;
    }

    return DispatchShortcutCommand(ownerWindow, commandOpt.value(), RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut);
}

[[nodiscard]] bool TryReclaimMainFolderViewFocusOnEscape(HWND ownerWindow, const MSG& msg) noexcept
{
    if (msg.message != WM_KEYDOWN && msg.message != WM_SYSKEYDOWN)
    {
        return false;
    }
    if (msg.wParam != static_cast<WPARAM>(VK_ESCAPE))
    {
        return false;
    }
    if (! ownerWindow || ! IsWindowEnabled(ownerWindow))
    {
        return false;
    }
    if (! g_hFolderWindow.load(std::memory_order_acquire) || GetFolderWindow().GetFocusedFolderViewHwnd() != nullptr)
    {
        return false;
    }
    if (GetFolderWindow().IsFocusInNavigationView())
    {
        return false;
    }

    return GetFolderWindow().TryRestoreActivePaneFolderViewFocus();
}

[[nodiscard]] bool IsCompareDirectoriesWindowMessageRoot(HWND root) noexcept
{
    if (! root)
    {
        return false;
    }

    std::array<wchar_t, 96> className{};
    const int len = GetClassNameW(root, className.data(), static_cast<int>(className.size()));
    if (len <= 0)
    {
        return false;
    }

    const std::wstring_view classNameView(className.data(), static_cast<size_t>(len));
    return OrdinalString::EqualsNoCase(classNameView, L"RedSalamander.CompareDirectoriesWindow");
}

[[nodiscard]] HWND TryGetFocusedFolderViewInCompareWindow(HWND compareWindow) noexcept
{
    if (! compareWindow)
    {
        return nullptr;
    }

    const HWND focus = GetFocus();
    if (! focus || (focus != compareWindow && ! IsChild(compareWindow, focus)))
    {
        return nullptr;
    }

    std::array<wchar_t, 96> className{};
    HWND current = focus;
    while (current && current != compareWindow)
    {
        className.fill(L'\0');
        const int len = GetClassNameW(current, className.data(), static_cast<int>(className.size()));
        if (len > 0 && OrdinalString::EqualsNoCase(std::wstring_view(className.data(), static_cast<size_t>(len)), L"RedSalamanderFolderView"))
        {
            return current;
        }

        current = GetParent(current);
    }

    return nullptr;
}

[[nodiscard]] bool IsFolderViewFocusedInCompareWindow(HWND compareWindow) noexcept
{
    return TryGetFocusedFolderViewInCompareWindow(compareWindow) != nullptr;
}

[[nodiscard]] bool DispatchShortcutCommandToCompareWindow(HWND compareWindow, std::wstring_view commandId) noexcept
{
    if (! compareWindow || commandId.empty())
    {
        return false;
    }

    const std::wstring_view originalCommandId = commandId;
    commandId                                 = CanonicalizeCommandId(commandId);
    if (ShortcutIds::IsUnassignedCommandId(commandId))
    {
        return true;
    }

    if (commandId == L"cmd/pane/selection/unselectAll")
    {
        const HWND folderView = TryGetFocusedFolderViewInCompareWindow(compareWindow);
        if (! folderView)
        {
            return false;
        }

        SendMessageW(folderView, WM_KEYDOWN, static_cast<WPARAM>(VK_ESCAPE), 0);
        return true;
    }

    const std::optional<unsigned int> wmCommandOpt = TryGetWmCommandId(commandId);
    if (! wmCommandOpt.has_value())
    {
        auto owned = std::make_unique<std::wstring>(originalCommandId);
        static_cast<void>(PostMessagePayload(compareWindow, WndMsg::kCompareDirectoriesExecuteCommand, 0, std::move(owned)));
        return true;
    }

    const WPARAM wp = MAKEWPARAM(static_cast<WORD>(wmCommandOpt.value()), 0);
    SendMessageW(compareWindow, WM_COMMAND, wp, 0);
    return true;
}

[[nodiscard]] bool TryHandleCompareWindowShortcutKeyDown(HWND mainWindow, HWND compareWindow, const MSG& msg) noexcept
{
    if (msg.message != WM_KEYDOWN && msg.message != WM_SYSKEYDOWN)
    {
        return false;
    }

    const uint32_t vk = static_cast<uint32_t>(msg.wParam);
    if (vk < VK_F1 || vk > VK_F12)
    {
        return false;
    }

    const uint32_t modifiers = GetCurrentShortcutModifiers();

    const std::optional<std::wstring_view> commandOpt = g_shortcutManager.FindFunctionBarCommand(vk, modifiers);
    if (! commandOpt.has_value())
    {
        // Consume unbound function keys so the focused control and static accelerator table
        // do not apply a hard-coded behavior when shortcuts are reconfigured.
        return true;
    }

    const std::wstring_view commandId = CanonicalizeCommandId(commandOpt.value());
    if (commandId.starts_with(L"cmd/app/"))
    {
        return DispatchShortcutCommand(mainWindow, commandId, RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut);
    }

    return DispatchShortcutCommandToCompareWindow(compareWindow, commandId);
}

[[nodiscard]] bool TryHandleCompareWindowFolderViewShortcutKeyDown(HWND mainWindow, HWND compareWindow, const MSG& msg) noexcept
{
    if (msg.message != WM_KEYDOWN && msg.message != WM_SYSKEYDOWN)
    {
        return false;
    }

    const uint32_t vk        = static_cast<uint32_t>(msg.wParam);
    const uint32_t modifiers = GetCurrentShortcutModifiers();

    const bool folderViewFocused = IsFolderViewFocusedInCompareWindow(compareWindow);
    if (! folderViewFocused)
    {
        // Avoid stealing keyboard traversal and text entry when focus isn't inside a FolderView,
        // but allow modified chords (Ctrl/Alt/Shift) to execute settings-backed commands.
        if (modifiers == 0u || vk == static_cast<uint32_t>(VK_TAB))
        {
            return false;
        }
    }

    const std::optional<std::wstring_view> commandOpt = g_shortcutManager.FindFolderViewCommand(
        vk, modifiers, Common::Keyboard::ScanCodeFromKeyMessageLParam(msg.lParam), Common::Keyboard::IsExtendedKeyMessageLParam(msg.lParam));
    if (! commandOpt.has_value())
    {
        return false;
    }

    const std::wstring_view commandId = CanonicalizeCommandId(commandOpt.value());
    if (commandId.starts_with(L"cmd/app/"))
    {
        return DispatchShortcutCommand(mainWindow, commandId, RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut);
    }

    return DispatchShortcutCommandToCompareWindow(compareWindow, commandId);
}

[[nodiscard]] bool IsVisibleAlertOverlayWindow(HWND hwnd) noexcept
{
    if (! hwnd || IsWindow(hwnd) == FALSE || IsWindowVisible(hwnd) == FALSE)
    {
        return false;
    }

    constexpr wchar_t kAlertOverlayWindowClassName[] = L"RedSalamander.AlertOverlayWindow";

    wchar_t className[64]{};
    const int classLen = GetClassNameW(hwnd, className, static_cast<int>(_countof(className)));
    return classLen > 0 && wcscmp(className, kAlertOverlayWindowClassName) == 0;
}

[[nodiscard]] bool TryDismissAlertOverlayWindow(HWND hwnd) noexcept
{
    if (! IsVisibleAlertOverlayWindow(hwnd))
    {
        return false;
    }

    SendMessageW(hwnd, WM_KEYDOWN, VK_ESCAPE, 0);
    return IsWindowVisible(hwnd) == FALSE;
}

[[nodiscard]] bool TryDismissAlertOverlaysOnEscape(HWND root) noexcept
{
    if (! root || IsWindow(root) == FALSE)
    {
        return false;
    }

    struct EnumState
    {
        HWND root      = nullptr;
        bool dismissed = false;
    };

    EnumState state{.root = root};
    EnumChildWindows(root,
                     [](HWND child, LPARAM lParam) noexcept -> BOOL
    {
        auto* state = reinterpret_cast<EnumState*>(lParam);
        if (! state)
        {
            return TRUE;
        }

        if (TryDismissAlertOverlayWindow(child))
        {
            state->dismissed = true;
            return FALSE; // stop enumeration
        }

        return TRUE;
    },
                     reinterpret_cast<LPARAM>(&state));
    if (state.dismissed)
    {
        return true;
    }

    const DWORD threadId = GetWindowThreadProcessId(root, nullptr);
    EnumThreadWindows(threadId,
                      [](HWND candidate, LPARAM lParam) noexcept -> BOOL
    {
        auto* state = reinterpret_cast<EnumState*>(lParam);
        if (! state || ! state->root)
        {
            return TRUE;
        }

        const HWND owner = GetWindow(candidate, GW_OWNER);
        if (! owner || GetAncestor(owner, GA_ROOT) != state->root)
        {
            return TRUE;
        }

        if (TryDismissAlertOverlayWindow(candidate))
        {
            state->dismissed = true;
            return FALSE;
        }

        return TRUE;
    },
                      reinterpret_cast<LPARAM>(&state));
    return state.dismissed;
}

#if defined(RS_ASAN_DEBUG_BUILD)
constexpr std::wstring_view kRedSalamanderBuildFlavor = L"ASan Debug";
#elif defined(_DEBUG)
constexpr std::wstring_view kRedSalamanderBuildFlavor = L"Debug";
#else
constexpr std::wstring_view kRedSalamanderBuildFlavor = L"Release";
#endif

[[nodiscard]] constexpr bool IsRedSalamanderDiagnosticsEnabledByDefault() noexcept
{
#if defined(_DEBUG) || defined(RS_ASAN_DEBUG_BUILD)
    return true;
#else
    return false;
#endif
}

constexpr wchar_t kRedSalamanderHelpText[] =
    L"RedSalamander\r\n"
    L"\r\n"
    L"Usage:\r\n"
    L"  RedSalamander.exe [options]\r\n"
    L"\r\n"
    L"Options:\r\n"
    L"  -h, --help, /?                 Show this help.\r\n"
    L"  --crash-probe                   Write a dump in the governed test run. --crash-test is an alias.\r\n"
    L"  --crash-probe-worker            Exercise competing faults in the governed test run.\r\n"
    L"  --etw                           Enable RedSalamander Info/Perf/Debug ETW diagnostics in Release; Debug and ASan Debug enable them by default.\r\n"
    L"  --perf                          Write RedSalamander perf metrics to the default JSONL path in Release; Debug and ASan Debug enable it by default.\r\n"
    L"  --perf=PATH                     Write RedSalamander perf metrics to a custom JSONL path.\r\n"
#ifdef ENABLE_TESTS
    L"  --selftest                      Run all debug self-test suites and exit.\r\n"
    L"  --compare-selftest              Run CompareDirectories self-test suite.\r\n"
    L"  --commands-selftest             Run Commands self-test suite.\r\n"
    L"  --fileops-selftest              Run FileOperations self-test suite.\r\n"
    L"  --selftest-no-activate          Prevent reviewed Compare/FileOperations or exact approved Commands cases from taking activation or keyboard "
    L"focus.\r\n"
    L"  --selftest-fail-fast            Stop after first failing self-test case.\r\n"
    L"  --selftest-case=NAME            Run the exact matching self-test case, a case-prefix family when NAME ends in '_', or comma-separated exact cases.\r\n"
    L"  --selftest-family=NAME          Run one governed Commands source family in a separate process.\r\n"
    L"  --selftest-crash-case=NAME      Raise an access violation when the exact matching self-test case starts; crash-signal proof only.\r\n"
    L"  --selftest-flaky-proof-case=NAME Fail the named case in suite context for classifier proof; exact-case and shuffle retries pass.\r\n"
    L"  --selftest-order-proof-case=NAME Fail the named case in suite/shuffle context for classifier proof; exact-case retry passes.\r\n"
    L"  --selftest-repeat=N             Run each matched self-test case N times in-process, clamped to [1, 100].\r\n"
    L"  --selftest-shuffle=SEED         Shuffle matched self-test case order with a reproducible decimal or 0x-prefixed seed.\r\n"
    L"  --selftest-list-cases           Emit self-test case inventory JSON and exit; combine with suite flags or --selftest-case.\r\n"
    L"  --selftest-perf-budget=PATH     Apply focused self-test performance budgets from a JSON5 file.\r\n"
    L"  --selftest-require-perf-budgets Fail focused perf selftests when no current-machine hard budget applies.\r\n"
    L"  --selftest-timeout-multiplier=N Multiply self-test timeouts by finite N, clamped to [0.1, 100.0] (default 1.0).\r\n"
#endif
    L"\r\n";

[[nodiscard]] constexpr std::wstring_view GetRedSalamanderHelpText() noexcept
{
    return kRedSalamanderHelpText;
}

[[nodiscard]] std::wstring GetLocalTimestampForFileName() noexcept
{
    SYSTEMTIME st{};
    ::GetLocalTime(&st);
    return std::format(L"{0:04}-{1:02}-{2:02}_{3:02}{4:02}{5:02}", st.wYear, st.wMonth, st.wDay, st.wHour, st.wMinute, st.wSecond);
}

[[nodiscard]] std::filesystem::path GetDefaultPerfJsonlPath(std::wstring_view appName) noexcept
{
    std::filesystem::path root;
    wil::unique_cotaskmem_string localAppData;
    if (SUCCEEDED(::SHGetKnownFolderPath(FOLDERID_LocalAppData, KF_FLAG_CREATE, nullptr, &localAppData)) && localAppData)
    {
        root = localAppData.get();
    }
    else
    {
        std::error_code ec;
        root = std::filesystem::temp_directory_path(ec);
        if (ec)
        {
            root = L".";
        }
    }

    std::wstring fileName(appName);
    fileName.push_back(L'_');
    fileName.append(GetLocalTimestampForFileName());
    fileName.append(L".jsonl");

    return root / L"RedSalamander" / L"Perf" / fileName;
}
} // namespace

bool DispatchApplicationCommand(HWND ownerWindow, std::wstring_view commandId, RedSalamander::Ui::CommandInvocationSource source) noexcept
{
    return ExecuteCommandById(ownerWindow, commandId, source);
}

bool ResolveCommandRuntimeStateFromWindow(
    HWND ownerWindow, HWND invocationOrigin, std::wstring_view commandId, CommandStateSource stateSource, CommandRuntimeState& state) noexcept
{
    state = {};
    if (commandId.empty())
    {
        state.enabled = false;
        return false;
    }

    const bool terminalCommand = commandId.starts_with(L"cmd/terminal/");
    if (! terminalCommand && stateSource != CommandStateSource::TerminalActions)
    {
        return true;
    }

    const HWND floatingRoot = GetFloatingTerminalWindowHandle();
    const bool floatingContext =
        floatingRoot != nullptr && ((invocationOrigin != nullptr && GetAncestor(invocationOrigin, GA_ROOT) == floatingRoot) || ownerWindow == floatingRoot);
    if (floatingContext)
    {
        return QueryFloatingTerminalCommandState(commandId, state);
    }
    if (g_hFolderWindow.load(std::memory_order_acquire))
    {
        return GetFolderWindow().QueryTerminalHostCommandState(invocationOrigin, commandId, state);
    }

    state.enabled = false;
    return true;
}

[[nodiscard]] bool DispatchShortcutCommandFromWindow(HWND ownerWindow, std::wstring_view commandId) noexcept
{
    return DispatchShortcutCommand(ownerWindow, commandId, RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut);
}

#ifdef ENABLE_TESTS
bool DebugDispatchShortcutCommand(HWND ownerWindow, std::wstring_view commandId) noexcept
{
    if (commandId == L"cmd/pane/selectCalculateDirectorySizeNext" && g_hFolderWindow.load(std::memory_order_acquire) &&
        ! GetFolderWindow().GetFocusedFolderViewHwnd())
    {
        // UI automation can lose foreground activation between directed input steps. Keep
        // this test-only seam on the real command-to-key route without forcing a focus
        // transition that intentionally exits integrated Quick Search.
        return SendKeyToFolderView(GetFolderWindow().GetActivePane(), VK_SPACE);
    }
    return DispatchShortcutCommand(ownerWindow, commandId, RedSalamander::Ui::CommandInvocationSource::SelfTest);
}

RedSalamander::Ui::ThemeCycleOverlayDebugSnapshot DebugGetThemeCycleOverlaySnapshot() noexcept
{
    return GetThemeCycleOverlay().DebugGetSnapshot();
}

HWND DebugGetThemeCycleOverlayWindowHandle() noexcept
{
    return GetThemeCycleOverlay().GetHwnd();
}

IRawElementProviderFragmentRoot* DebugCreateThemeCycleOverlayAccessibilityProvider() noexcept
{
    return GetThemeCycleOverlay().DebugCreateAccessibilityProvider();
}

bool DebugCaptureThemeCycleOverlayBitmap(DxUi::WindowHostBitmapCapture& capture) noexcept
{
    return GetThemeCycleOverlay().DebugCaptureBitmap(capture);
}

void DebugHideThemeCycleOverlay() noexcept
{
    GetThemeCycleOverlay().Hide();
}

void DebugAdvanceThemeCycleOverlayTo(uint64_t nowTickMs) noexcept
{
    GetThemeCycleOverlay().DebugAdvanceTo(nowTickMs);
}

void DebugDismissThemeCycleOverlay() noexcept
{
    GetThemeCycleOverlay().DebugDismissImmediately();
}

void DebugSetForceThemeCycleDismissTimerFailure(bool force) noexcept
{
    GetThemeCycleOverlay().DebugSetForceDismissTimerFailure(force);
}

void DebugSimulateThemeCycleOverlayDeviceLoss() noexcept
{
    GetThemeCycleOverlay().DebugSimulateDeviceLoss();
}

void DebugSelectThemeTarget(HWND ownerWindow, std::wstring_view themeId, RedSalamander::Ui::CommandInvocationSource source) noexcept
{
    SelectThemeTarget(ownerWindow, themeId, source);
}

std::vector<RedSalamander::Ui::ThemeCycleOverlayTheme> DebugBuildThemeCycleRing()
{
    return BuildThemeCycleRing();
}

void DebugReloadShortcutsFromSettings() noexcept
{
    ReloadShortcutsFromSettings();
}

void DebugSetRereadAssociationsSettingsForTest(const Common::Settings::Settings* settings) noexcept
{
    const std::scoped_lock lock(g_debugRereadAssociationsMutex);
    g_debugRereadAssociationsSettingsOverride = settings;
}

void DebugResetRereadAssociationsSnapshot() noexcept
{
    const std::scoped_lock lock(g_debugRereadAssociationsMutex);
    g_debugRereadAssociationsSnapshot      = {};
    g_debugRereadAssociationsSnapshotValid = false;
}

bool DebugGetRereadAssociationsSnapshot(RereadAssociationsDebugSnapshot& out) noexcept
{
    const std::scoped_lock lock(g_debugRereadAssociationsMutex);
    out = g_debugRereadAssociationsSnapshot;
    return g_debugRereadAssociationsSnapshotValid;
}

std::wstring_view DebugGetRedSalamanderHelpText() noexcept
{
    return GetRedSalamanderHelpText();
}

bool DebugIsRedSalamanderDiagnosticsEnabledByDefault() noexcept
{
    return IsRedSalamanderDiagnosticsEnabledByDefault();
}
#endif // ENABLE_TESTS

namespace
{
[[nodiscard]] HRESULT ReportDxUiFailure(const DxUi::Failure::Record& record) noexcept
{
    const EXCEPTION_RECORD* exceptionPtr =
        ((record.flags & DxUi::Failure::PreferObservedException) != 0u || record.exception.ExceptionCode != 0u) ? &record.exception : nullptr;
    const CONTEXT* contextPtr = record.context.ContextFlags != 0u ? &record.context : nullptr;
    const DWORD fallbackCode =
        record.exception.ExceptionCode != 0u ? record.exception.ExceptionCode : (FAILED(record.result) ? static_cast<DWORD>(record.result) : 0xE0445855u);
    const DWORD threadId = record.threadId != 0u ? record.threadId : GetCurrentThreadId();
    return CrashHandler::WriteExceptionDump(exceptionPtr, contextPtr, threadId, fallbackCode);
}
} // namespace

// Separate function with C++ objects (cannot use __try/__except)
static int RunApplication(HINSTANCE hInstance, int nCmdShow)
{
    const auto hasArg = [](PCWSTR needle) noexcept -> bool
    {
        if (! needle || needle[0] == L'\0')
        {
            return false;
        }

        int argc = 0;
        wil::unique_hlocal_ptr<wchar_t*> argv(::CommandLineToArgvW(::GetCommandLineW(), &argc));
        if (! argv || argc <= 1)
        {
            return false;
        }

        for (int i = 1; i < argc; ++i)
        {
            const wchar_t* arg = argv.get()[i];
            if (! arg || arg[0] == L'\0')
            {
                continue;
            }

            if (CompareStringOrdinal(arg, -1, needle, -1, TRUE) == CSTR_EQUAL)
            {
                return true;
            }
        }

        return false;
    };

    const auto getArgValue = [](PCWSTR prefix, std::wstring& value) noexcept -> bool
    {
        if (! prefix || prefix[0] == L'\0')
        {
            return false;
        }

        int argc = 0;
        wil::unique_hlocal_ptr<wchar_t*> argv(::CommandLineToArgvW(::GetCommandLineW(), &argc));
        if (! argv || argc <= 1)
        {
            return false;
        }

        const size_t prefixLen = wcslen(prefix);
        if (prefixLen == 0)
        {
            return false;
        }

        for (int i = 1; i < argc; ++i)
        {
            const wchar_t* arg = argv.get()[i];
            if (! arg)
            {
                continue;
            }

            if (_wcsnicmp(arg, prefix, prefixLen) != 0)
            {
                continue;
            }

            value = arg + prefixLen;
            return true;
        }

        return false;
    };

    const bool selfTestRequested = hasArg(L"--selftest") || hasArg(L"--compare-selftest") || hasArg(L"--commands-selftest") || hasArg(L"--fileops-selftest");
#ifdef ENABLE_TESTS
    // An assertion or failed STL check in a self-test exits with code 3 and sends its report to stderr.
    // Interactive Debug runs retain their debugger dialogs.
    if (selfTestRequested)
    {
        RedSalamander::TestSupport::RouteFailureReportsAwayFromDialogs();
    }
#endif

    const auto writeHelpText = [](std::wstring_view text) -> void
    {
        auto tryWrite = [](HANDLE handle, std::wstring_view msg) -> bool
        {
            if (! handle || handle == INVALID_HANDLE_VALUE)
            {
                return false;
            }

            DWORD mode = 0;
            if (GetConsoleMode(handle, &mode) != FALSE)
            {
                DWORD written = 0;
                return WriteConsoleW(handle, msg.data(), static_cast<DWORD>(msg.size()), &written, nullptr) != FALSE;
            }

            const std::string utf8 = Common::Strings::Utf8FromUtf16ReplacingInvalid(msg);
            if (utf8.empty() && ! msg.empty())
            {
                return false;
            }

            DWORD written = 0;
            return WriteFile(handle, utf8.data(), static_cast<DWORD>(utf8.size()), &written, nullptr) != FALSE;
        };

        if (tryWrite(GetStdHandle(STD_OUTPUT_HANDLE), text))
        {
            return;
        }

        const bool hadConsole = GetConsoleWindow() != nullptr;
        if (! hadConsole)
        {
            if (AttachConsole(ATTACH_PARENT_PROCESS) == FALSE)
            {
                const DWORD err = GetLastError();
                if (err != ERROR_ACCESS_DENIED)
                {
                    static_cast<void>(AllocConsole());
                }
            }
        }

        wil::unique_handle conout(CreateFileW(L"CONOUT$", GENERIC_WRITE, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr, OPEN_EXISTING, 0, nullptr));
        if (conout && tryWrite(conout.get(), text))
        {
            return;
        }

        std::wstring boxed(text);
        ShowFatalErrorDialog(nullptr, L"RedSalamander Help", boxed.c_str());
    };

    if (hasArg(L"--help") || hasArg(L"-h") || hasArg(L"/?"))
    {
        writeHelpText(GetRedSalamanderHelpText());
        return 0;
    }

#ifndef ENABLE_TESTS
    std::wstring unsupportedSelfTestArg;
    if (selfTestRequested || hasArg(L"--selftest-fail-fast") || hasArg(L"--selftest-list-cases") || hasArg(L"--selftest-no-activate") ||
        getArgValue(L"--selftest-case=", unsupportedSelfTestArg) || getArgValue(L"--selftest-family=", unsupportedSelfTestArg) ||
        getArgValue(L"--selftest-crash-case=", unsupportedSelfTestArg) || getArgValue(L"--selftest-repeat=", unsupportedSelfTestArg) ||
        getArgValue(L"--selftest-shuffle=", unsupportedSelfTestArg) || getArgValue(L"--selftest-flaky-proof-case=", unsupportedSelfTestArg) ||
        getArgValue(L"--selftest-order-proof-case=", unsupportedSelfTestArg) || getArgValue(L"--selftest-perf-budget=", unsupportedSelfTestArg) ||
        hasArg(L"--selftest-require-perf-budgets") || getArgValue(L"--selftest-timeout-multiplier=", unsupportedSelfTestArg))
    {
        Debug::Error(L"Self-test command-line arguments require ENABLE_TESTS.");
        return 2;
    }
#endif

    const bool workerCrashProbe = hasArg(L"--crash-probe-worker");
    if (workerCrashProbe || hasArg(L"--crash-probe") || hasArg(L"--crash-test"))
    {
        if (selfTestRequested)
            return 2;
        std::error_code error;
        const auto leaf           = std::to_wstring(GetCurrentProcessId()) + L"-" + std::to_wstring(GetTickCount64());
        const auto probeDirectory = RedSalamander::TestSupport::AcquireTestDirectory({.harnessSegment      = L"crash-probe",
                                                                                      .leafSegment         = leaf,
                                                                                      .fallbackRunIdPrefix = L"crash-probe",
                                                                                      .kind          = RedSalamander::TestSupport::TestDirectoryKind::Artifacts,
                                                                                      .cleanExisting = false},
                                                                                     error);
        if (error || probeDirectory.empty() || FAILED(CrashHandler::InstallForProbe(probeDirectory)))
            return 2;
        CrashHandler::TriggerCrashTest(workerCrashProbe);
    }
    // A test-owned process retains its isolated failure-reporting path and leaves the product crash store alone.
    const bool interactiveStartup = ! selfTestRequested;
    if (interactiveStartup)
    {
        const HRESULT crashHr = CrashHandler::Install();
        if (FAILED(crashHr))
        {
            Debug::Error(L"Failed to initialize crash reporting: 0x{:08X}", static_cast<unsigned>(crashHr));
            return 2;
        }
    }
#ifdef ENABLE_TESTS
    else if (! hasArg(L"--selftest-list-cases"))
    {
        std::error_code selfTestCrashError;
        const auto leaf                   = std::format(L"pid-{}-{}", GetCurrentProcessId(), GetTickCount64());
        const auto selfTestCrashDirectory = RedSalamander::TestSupport::AcquireTestDirectory({.harnessSegment      = L"selftest-crashes",
                                                                                              .leafSegment         = leaf,
                                                                                              .fallbackRunIdPrefix = L"selftest-crashes",
                                                                                              .kind = RedSalamander::TestSupport::TestDirectoryKind::Artifacts,
                                                                                              .cleanExisting = false},
                                                                                             selfTestCrashError);
        if (! selfTestCrashError && ! selfTestCrashDirectory.empty())
        {
            static_cast<void>(CrashHandler::InstallForProbe(selfTestCrashDirectory));
        }
    }
    const auto cleanupSelfTestCrashDir = wil::scope_exit([interactiveStartup]() noexcept
    {
        if (! interactiveStartup)
        {
            CrashHandler::ReleaseCleanSelfTestDirectory();
        }
    });
#endif

    if (hasArg(L"--etw"))
    {
        Debug::detail::SetRuntimeMonitorDiagnosticsEnabled(true);
        static_cast<void>(::SetEnvironmentVariableW(L"REDSALAMANDER_DIAGNOSTICS_ETW", L"1"));
    }
    std::wstring perfJsonlPath;
    const bool customPerfPath = getArgValue(L"--perf=", perfJsonlPath);
    if (customPerfPath || hasArg(L"--perf") || IsRedSalamanderDiagnosticsEnabledByDefault())
    {
        const std::filesystem::path perfPath =
            (customPerfPath && ! perfJsonlPath.empty()) ? std::filesystem::path(perfJsonlPath) : GetDefaultPerfJsonlPath(L"RedSalamander");
        Debug::Perf::ConfigureJsonlOutput(perfPath, L"RedSalamander", kRedSalamanderBuildFlavor);
    }

    std::optional<Debug::Perf::Scope> startupPerf;
    startupPerf.emplace(L"App.Startup.UntilMessageLoop");
    startupPerf->SetDetail(kAppId);

    StartupMetrics::Initialize();

#ifdef ENABLE_TESTS
    RedSalamander::TestSupport::ScopedWindowActivationBlocker selfTestActivationBlocker;
    const bool explicitNoActivate = hasArg(L"--selftest-no-activate");
    std::wstring selectedCaptureCase;
    std::wstring selectedCaptureProof;
    const bool selectedNoActivationCommandsCase =
        hasArg(L"--commands-selftest") && getArgValue(L"--selftest-case=", selectedCaptureCase) &&
        (selectedCaptureCase == L"cmd_product_documentation_gallery" || CommandsSelfTest::CanRunWithoutActivation(selectedCaptureCase)) &&
        ! hasArg(L"--selftest") && ! hasArg(L"--compare-selftest") && ! hasArg(L"--fileops-selftest") &&
        ! getArgValue(L"--selftest-flaky-proof-case=", selectedCaptureProof) && ! getArgValue(L"--selftest-order-proof-case=", selectedCaptureProof) &&
        ! getArgValue(L"--selftest-crash-case=", selectedCaptureProof);
    const bool selectedSafeSuite          = hasArg(L"--compare-selftest") || hasArg(L"--fileops-selftest") || selectedNoActivationCommandsCase;
    const bool selectedGalleryInteraction = hasArg(L"--fileops-selftest") && getArgValue(L"--selftest-case=", selectedCaptureCase) &&
                                            _wcsicmp(selectedCaptureCase.c_str(), L"FileOps_VisualGalleryInteraction") == 0;
    const bool selectedFocusSuite =
        hasArg(L"--selftest") || (hasArg(L"--commands-selftest") && ! selectedNoActivationCommandsCase) || selectedGalleryInteraction;
    const HWND previousGalleryForeground = selectedGalleryInteraction ? GetForegroundWindow() : nullptr;
    const auto restoreGalleryForeground  = wil::scope_exit([&]
    {
        if (previousGalleryForeground && IsWindow(previousGalleryForeground))
            Common::RequestForegroundWindow(previousGalleryForeground);
    });
    if (explicitNoActivate && (! selectedSafeSuite || selectedFocusSuite))
    {
        Debug::Error(L"--selftest-no-activate requires a reviewed no-activation suite or an exact approved Commands case.");
        return 2;
    }
    // Warn before startup can activate a Commands test window. The suite and
    // its directed-input probes borrow this one process-lifetime surface.
    const bool needsInputWarning = selectedFocusSuite && ! hasArg(L"--selftest-list-cases");
    const RedSalamander::TestSupport::DirectedSelfTestInputWarning inputWarning(nullptr, needsInputWarning);
    if (needsInputWarning && ! inputWarning.IsVisible())
    {
        Debug::Error(L"Failed to display the foreground-input selftest warning.");
        return 2;
    }
    if (selectedSafeSuite && ! selectedFocusSuite)
    {
        if (! selfTestActivationBlocker.Start())
        {
            Debug::ErrorWithLastError(L"Failed to install the self-test no-activation guard.");
            return 2;
        }
    }

#endif

#ifdef ENABLE_TESTS
    g_selfTestOptions                  = SelfTest::GetSelfTestOptions();
    g_selfTestOptions.failFast         = hasArg(L"--selftest-fail-fast");
    g_selfTestOptions.timeoutScale     = kSelfTestTimeoutMultiplierDefault;
    g_selfTestOptions.writeJsonSummary = true;
    g_selfTestOptions.caseFilter.clear();
    g_selfTestOptions.commandsFamily.clear();
    g_selfTestOptions.repeatCount = kSelfTestRepeatDefault;
    g_selfTestOptions.repeatIndex = 1u;
    g_selfTestOptions.shuffleSeed.reset();
    g_selfTestOptions.crashCaseName.clear();
    g_selfTestOptions.flakyProofCaseName.clear();
    g_selfTestOptions.orderProofCaseName.clear();
    g_selfTestOptions.classifierProofSuiteContext   = false;
    g_selfTestOptions.classifierProofShuffleContext = false;
    g_selfTestOptions.perfBudgetPath.clear();
    g_selfTestOptions.requirePerfBudgets = hasArg(L"--selftest-require-perf-budgets");

    std::wstring multiplierArg;
    if (getArgValue(L"--selftest-timeout-multiplier=", multiplierArg))
    {
        const SelfTestTimeoutMultiplierParseResult parsed = ParseSelfTestTimeoutMultiplier(multiplierArg);
        if (! parsed.valid)
        {
            return 2;
        }

        g_selfTestOptions.timeoutScale = parsed.value;
    }

    std::wstring caseFilterArg;
    if (getArgValue(L"--selftest-case=", caseFilterArg))
    {
        g_selfTestOptions.caseFilter = std::move(caseFilterArg);
    }

    std::wstring commandsFamilyArg;
    if (getArgValue(L"--selftest-family=", commandsFamilyArg))
    {
        if (! hasArg(L"--commands-selftest") || ! CommandsSelfTest::IsKnownFamily(commandsFamilyArg))
        {
            Debug::Error(L"--selftest-family requires --commands-selftest and a known Commands family name.");
            return 2;
        }
        g_selfTestOptions.commandsFamily = std::move(commandsFamilyArg);
    }

    std::wstring repeatArg;
    if (getArgValue(L"--selftest-repeat=", repeatArg))
    {
        const SelfTestRepeatCountParseResult parsed = ParseSelfTestRepeatCount(repeatArg);
        if (! parsed.valid)
        {
            return 2;
        }

        g_selfTestOptions.repeatCount = parsed.value;
    }

    std::wstring shuffleArg;
    if (getArgValue(L"--selftest-shuffle=", shuffleArg))
    {
        const SelfTestShuffleSeedParseResult parsed = ParseSelfTestShuffleSeed(shuffleArg);
        if (! parsed.valid)
        {
            return 2;
        }

        g_selfTestOptions.shuffleSeed = parsed.value;
    }

    std::wstring crashCaseArg;
    if (getArgValue(L"--selftest-crash-case=", crashCaseArg))
    {
        g_selfTestOptions.crashCaseName = std::move(crashCaseArg);
    }

    std::wstring flakyProofCaseArg;
    if (getArgValue(L"--selftest-flaky-proof-case=", flakyProofCaseArg))
    {
        g_selfTestOptions.flakyProofCaseName = std::move(flakyProofCaseArg);
    }

    std::wstring orderProofCaseArg;
    if (getArgValue(L"--selftest-order-proof-case=", orderProofCaseArg))
    {
        g_selfTestOptions.orderProofCaseName = std::move(orderProofCaseArg);
    }

    std::wstring perfBudgetArg;
    if (getArgValue(L"--selftest-perf-budget=", perfBudgetArg))
    {
        g_selfTestOptions.perfBudgetPath = std::filesystem::path(perfBudgetArg);
    }

    if (hasArg(L"--selftest-list-cases"))
    {
        const bool selfTestArgSelected  = hasArg(L"--selftest");
        const bool compareArgSelected   = hasArg(L"--compare-selftest");
        const bool commandsArgSelected  = hasArg(L"--commands-selftest");
        const bool fileOpsArgSelected   = hasArg(L"--fileops-selftest");
        const bool explicitSuiteRequest = selfTestArgSelected || compareArgSelected || commandsArgSelected || fileOpsArgSelected;

        const bool includeCompare  = selfTestArgSelected || compareArgSelected || ! explicitSuiteRequest;
        const bool includeCommands = selfTestArgSelected || commandsArgSelected || ! explicitSuiteRequest;
        const bool includeFileOps  = selfTestArgSelected || fileOpsArgSelected || ! explicitSuiteRequest;

        g_selfTestOptions.writeJsonSummary = false;
        g_selfTestOptions.listCasesOnly    = true;
        SelfTest::GetSelfTestOptions()     = g_selfTestOptions;
        writeHelpText(BuildSelfTestCaseListJson(g_selfTestOptions, includeCompare, includeCommands, includeFileOps));
        return 0;
    }

    if (hasArg(L"--selftest"))
    {
        g_runFileOpsSelfTest            = true;
        g_runCompareDirectoriesSelfTest = true;
        g_runCommandsSelfTest           = true;
        HostSetAutoAcceptPrompts(true);
    }

    if (hasArg(L"--fileops-selftest"))
    {
        g_runFileOpsSelfTest = true;
        HostSetAutoAcceptPrompts(true);
    }

    if (hasArg(L"--compare-selftest"))
    {
        g_runCompareDirectoriesSelfTest = true;
    }

    if (hasArg(L"--commands-selftest"))
    {
        g_runCommandsSelfTest = true;
    }

    const bool selfTestShuffleSupported = g_runCommandsSelfTest || g_runCompareDirectoriesSelfTest || g_runFileOpsSelfTest;
    if (g_selfTestOptions.shuffleSeed.has_value() && ! selfTestShuffleSupported)
    {
        Debug::Error(L"--selftest-shuffle is currently supported for --commands-selftest, --compare-selftest, and --fileops-selftest.");
        return 2;
    }

    if (g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest)
    {
        g_selfTestOptions.capturePerfJsonl =
            customPerfPath || hasArg(L"--perf") || ! g_runFileOpsSelfTest || ! FileOperationsSelfTest::UsesReadyToVisibleProbe(g_selfTestOptions.caseFilter);
        if (! TryAcquireSelfTestRunMutex())
        {
            return 3;
        }

        SelfTest::GetSelfTestOptions() = g_selfTestOptions;
        if (! SelfTest::RotateSelfTestRuns())
        {
            Debug::Error(L"Self-test artifact rotation failed; retained runs require review before retrying.");
            return 1;
        }
        ResetSelfTestRunState();
        SelfTest::InitSelfTestRun(g_selfTestOptions);
    }
#endif

    HRESULT comHr       = S_OK;
    bool comInitialized = false;
    {
        SplashScreen::IfExistSetText(L"Initializing COM...");
        Debug::Perf::Scope perf(L"App.Startup.CoInitializeEx");
        comHr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
        perf.SetHr(comHr);

        if (SUCCEEDED(comHr))
        {
            comInitialized = true;
        }
        else if (comHr == RPC_E_CHANGED_MODE)
        {
            Debug::Warning(L"CoInitializeEx returned RPC_E_CHANGED_MODE; COM is already initialized with a different threading model.");
        }
        else
        {
            Debug::Warning(L"CoInitializeEx failed: 0x{:08X}", comHr);
        }
    }

    const auto comCleanup = wil::scope_exit([&]
    {
        if (comInitialized)
        {
            CoUninitialize();
        }
    });

    Common::DxUiFailureHost dxUiFailureHost;
    {
        Debug::Perf::Scope perf(L"App.Startup.DxUiFailureHost");
        const HRESULT failureHostHr = dxUiFailureHost.Start(&ReportDxUiFailure);
        perf.SetHr(failureHostHr);
        if (FAILED(failureHostHr))
        {
            Debug::Error(L"DxUiFailureHost::Start failed: 0x{:08X}", static_cast<unsigned long>(failureHostHr));
            return 2;
        }
    }

    auto uiFolderWindow               = std::make_unique<FolderWindow>();
    auto uiThemeCycleOverlay          = std::make_unique<RedSalamander::Ui::ThemeCycleOverlayWindow>();
    auto uiMainMenuBarHost            = std::make_unique<MainMenuBarHost>();
    g_folderWindowPtr                 = uiFolderWindow.get();
    g_themeCycleOverlayPtr            = uiThemeCycleOverlay.get();
    g_mainMenuBarHostPtr              = uiMainMenuBarHost.get();
    const auto resetUiRuntimePointers = wil::scope_exit([]() noexcept
    {
        g_mainMenuBarHostPtr   = nullptr;
        g_themeCycleOverlayPtr = nullptr;
        g_folderWindowPtr      = nullptr;
    });
    ConfigureHostServices(*uiFolderWindow, g_hFolderWindow, g_settings);

    const auto shutdownProcessSingletons = wil::scope_exit([]
    {
        // The splash screen owns a WindowHost on a worker UI thread. Close and join it
        // before shutting down plugin managers and the global DxUi host sweep so teardown
        // quiesces cleanly before DxUiFailureHost retires.
        SplashScreen::CloseIfExist();
        if (g_mainMenuBarHostPtr)
        {
            g_mainMenuBarHostPtr->Destroy();
        }
        ShutdownCommandPaletteWindow();
        ShutdownFloatingTerminalWindow();
        ShutdownHostServicesUi();
        FileSystemPluginManager::GetInstance().Shutdown(g_settings);
        ViewerPluginManager::GetInstance().Shutdown(g_settings);
        DxUi::ShutdownAllWindowHostsForProcessExit();
        DxUi::ShutdownNativeTextInputForCurrentThread();
        IconCache::GetInstance().Shutdown();

        if (IsRunningAnySelfTest())
        {
            return;
        }

        // Process-lifetime singletons are intentionally leaked to avoid static destruction order hazards.
        // Explicitly release their resources before COM/CRT teardown to keep shutdown smooth and memory-bounded.
        RedSalamander::Ui::AnimationDispatcher::GetInstance().Shutdown();
        DirectoryInfoCache::GetInstance().Shutdown();
    });

    const ThemeMode envTheme = GetInitialThemeModeFromEnvironment();
    g_themeMode              = envTheme;

    const std::filesystem::path themesDir = GetThemesDirectory();
    if (! themesDir.empty())
    {
        SplashScreen::IfExistSetText(L"Loading theme definitions...");
        Debug::Perf::Scope perf(L"App.Startup.LoadThemeDefinitions");
        perf.SetDetail(themesDir.native());
        Common::Settings::LoadThemeDefinitionsFromDirectory(themesDir, g_fileThemes);
    }

    HRESULT settingsHr = S_OK;
    Common::Settings::SettingsLoadRecoveryInfo settingsRecovery{};
    {
        SplashScreen::IfExistSetText(L"Loading app settings...");
        Debug::Perf::Scope perf(L"App.Startup.LoadSettings");
        perf.SetDetail(kAppId);
        settingsHr = Common::Settings::LoadSettingsWithRecoveryInfo(kAppId, g_settings, &settingsRecovery);
        perf.SetHr(settingsHr);
    }
    if (SUCCEEDED(settingsHr))
    {
        Localization::RegisterResourceOwner(kAppId, GetModuleHandleW(nullptr));
        Localization::ApplyLanguagePreference(GetLanguagePreferenceFromSettings(g_settings));
    }
    if (settingsHr == S_OK || ! settingsRecovery.sectionRecoveries.empty())
    {
        std::wstring_view themeId = g_settings.theme.currentThemeId;
        if (themeId.rfind(L"user/", 0) == 0)
        {
            const auto* def = FindThemeById(themeId);
            if (def)
            {
                themeId = def->baseThemeId;
            }
        }
        g_themeMode = ThemeModeFromThemeId(themeId);
    }
    else
    {
        g_settings.theme.currentThemeId = ThemeIdFromThemeMode(envTheme);
    }

    if (interactiveStartup)
    {
        CrashQuarantine::OfferPreviousCrashRecovery(g_settings, [](Common::Settings::Settings& updated) noexcept -> HRESULT {
            return SettingsHotReload::SaveSettingsAndSchema(kAppId, updated);
        }, Common::Settings::GetSettingsPath(kAppId));
    }

#ifdef ENABLE_TESTS
    const bool runHeadlessCompareSelfTest = g_runCompareDirectoriesSelfTest && ! g_runFileOpsSelfTest && ! g_runCommandsSelfTest &&
                                            ! CompareDirectoriesSelfTest::RequiresHostServices(g_selfTestOptions);
    const bool anySelfTest                = g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest;
#else
    const bool runHeadlessCompareSelfTest = false;
    const bool anySelfTest                = false;
#endif

    if (! settingsRecovery.connectionProfileIdMigrations.empty())
    {
        const HRESULT migrationSaveHr = Common::Settings::SaveSettings(kAppId, g_settings);
        if (FAILED(migrationSaveHr))
        {
            Debug::Error(L"Failed to persist migrated connection profile IDs (count={}, hr=0x{:08X}).",
                         settingsRecovery.connectionProfileIdMigrations.size(),
                         static_cast<unsigned long>(migrationSaveHr));
        }

        if (! anySelfTest)
        {
            const std::wstring title = LoadStringResource(nullptr, IDS_CAPTION_CONNECTION_PROFILE_IDS_MIGRATED);
            std::wstring message     = FormatStringResource(nullptr,
                                                            IDS_FMT_CONNECTION_PROFILE_IDS_MIGRATED,
                                                            settingsRecovery.connectionProfileIdMigrations.size(),
                                                            settingsRecovery.settingsPath.wstring());
            if (FAILED(migrationSaveHr))
            {
                message.append(L"\r\n\r\n");
                message.append(FormatStringResource(
                    nullptr, IDS_FMT_SETTINGS_SAVE_FAILED, settingsRecovery.settingsPath.wstring(), static_cast<unsigned long>(migrationSaveHr)));
            }
            if (! g_settings.persistence.lastRetainedBackupPath.empty())
            {
                message.append(L"\r\n\r\n");
                message.append(g_settings.persistence.lastRetainedBackupPath.native());
            }
            MessageBoxCenteredText(nullptr, message, title, MB_OK | MB_ICONWARNING);
        }
    }

    if (! anySelfTest && g_settings.persistence.savePermission == Common::Settings::SettingsSavePermission::ExplicitReplacementRequired)
    {
        const std::wstring title   = LoadStringResource(nullptr, IDS_CAPTION_SETTINGS_NEWER_VERSION_PRESERVED);
        const std::wstring message = FormatStringResource(
            nullptr, IDS_FMT_SETTINGS_NEWER_VERSION_PRESERVED, settingsRecovery.unsupportedSchemaVersion, settingsRecovery.settingsPath.wstring());
        const int choice = MessageBoxCenteredText(nullptr, message, title, MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2);
        if (choice == IDYES)
        {
            std::filesystem::path backupPath;
            const HRESULT replaceHr = SettingsHotReload::ReplaceBlockedSettingsAndSchema(kAppId, g_settings, backupPath);
            if (FAILED(replaceHr))
            {
                std::wstring failure =
                    FormatStringResource(nullptr, IDS_FMT_SETTINGS_SAVE_FAILED, settingsRecovery.settingsPath.wstring(), static_cast<unsigned long>(replaceHr));
                if (! g_settings.persistence.lastRetainedBackupPath.empty())
                {
                    failure.append(L"\r\n\r\n");
                    failure.append(g_settings.persistence.lastRetainedBackupPath.native());
                }
                MessageBoxCenteredText(nullptr, failure, title, MB_OK | MB_ICONERROR);
            }
            else if (! g_settings.persistence.lastRetainedBackupPath.empty())
            {
                const std::wstring noticeTitle   = LoadStringResource(nullptr, IDS_CAPTION_SETTINGS_RESTORED_DEFAULTS);
                const std::wstring noticeMessage = FormatStringResource(nullptr,
                                                                        IDS_FMT_SETTINGS_RESTORED_DEFAULTS_BACKUP,
                                                                        settingsRecovery.settingsPath.wstring(),
                                                                        g_settings.persistence.lastRetainedBackupPath.wstring());
                MessageBoxCenteredText(nullptr, noticeMessage, noticeTitle, MB_OK | MB_ICONWARNING);
            }
        }
    }
    else if (! anySelfTest && settingsRecovery.backedUp && ! settingsRecovery.backupPath.empty())
    {
        const std::wstring title = LoadStringResource(nullptr, IDS_CAPTION_SETTINGS_RESTORED_DEFAULTS);
        const std::wstring message =
            settingsRecovery.reason == Common::Settings::SettingsLoadRecoveryReason::UnsupportedSchemaVersion
                ? FormatStringResource(nullptr,
                                       IDS_FMT_SETTINGS_RESTORED_DEFAULTS_UNSUPPORTED_SCHEMA_BACKUP,
                                       settingsRecovery.unsupportedSchemaVersion,
                                       settingsRecovery.settingsPath.wstring(),
                                       settingsRecovery.backupPath.wstring())
                : FormatStringResource(
                      nullptr, IDS_FMT_SETTINGS_RESTORED_DEFAULTS_BACKUP, settingsRecovery.settingsPath.wstring(), settingsRecovery.backupPath.wstring());
        MessageBoxCenteredText(nullptr, message, title, MB_OK | MB_ICONWARNING);
    }
    else if (! anySelfTest && ! settingsRecovery.retainedBackupPath.empty())
    {
        const std::wstring title   = LoadStringResource(nullptr, IDS_CAPTION_SETTINGS_RESTORED_DEFAULTS);
        const std::wstring message = FormatStringResource(
            nullptr, IDS_FMT_SETTINGS_RESTORED_DEFAULTS_BACKUP, settingsRecovery.settingsPath.wstring(), settingsRecovery.retainedBackupPath.wstring());
        MessageBoxCenteredText(nullptr, message, title, MB_OK | MB_ICONWARNING);
    }

    const bool showSplash      = ! anySelfTest && ! runHeadlessCompareSelfTest && (! g_settings.startup.has_value() || g_settings.startup->showSplash);
    const auto setSplashStatus = [&](std::wstring_view status) noexcept
    {
        if (showSplash)
        {
            SplashScreen::IfExistSetText(status);
        }
    };

    if (showSplash)
    {
        setSplashStatus(L"Starting RedSalamander...");
        SplashScreen::BeginDelayedOpen(std::chrono::milliseconds(300), hInstance);
    }

    {
        if (showSplash)
        {
            setSplashStatus(L"Warming visual resources...");
        }
        Debug::Perf::Scope perf(L"App.Startup.QueueNavigationViewWarmup");
        const BOOL queued = runHeadlessCompareSelfTest ? TRUE : TrySubmitThreadpoolCallback([](PTP_CALLBACK_INSTANCE /*instance*/, void* /*context*/) noexcept {
            NavigationView::WarmSharedDeviceResources();
        }, nullptr, nullptr);
        perf.SetHr(queued ? S_OK : E_FAIL);
    }

    {
        if (showSplash)
        {
            setSplashStatus(L"Preparing keyboard shortcuts...");
        }
        Debug::Perf::Scope perf(L"App.Startup.Shortcuts.Initialize");
        ShortcutDefaults::EnsureShortcutsInitialized(g_settings);
        ReloadShortcutsFromSettings();
    }

    HRESULT pluginHr = S_OK;
    {
        if (showSplash)
        {
            setSplashStatus(L"Initializing file-system plugins...");
        }
        Debug::Perf::Scope perf(L"App.Startup.Plugins.Initialize.FileSystems");
        perf.SetDetail(kAppId);
        pluginHr = FileSystemPluginManager::GetInstance().Initialize(g_settings);
        perf.SetHr(pluginHr);
    }
    if (FAILED(pluginHr))
    {
        Debug::Warning(L"FileSystemPluginManager::Initialize failed (hr=0x{:08X})", static_cast<unsigned long>(pluginHr));
    }

    HRESULT viewerHr = S_OK;
    {
        if (showSplash)
        {
            setSplashStatus(L"Initializing viewer plugins...");
        }
        Debug::Perf::Scope perf(L"App.Startup.Plugins.Initialize.Viewers");
        perf.SetDetail(kAppId);
        viewerHr = ViewerPluginManager::GetInstance().Initialize(g_settings);
        perf.SetHr(viewerHr);
    }
    if (FAILED(viewerHr))
    {
        Debug::Warning(L"ViewerPluginManager::Initialize failed (hr=0x{:08X})", static_cast<unsigned long>(viewerHr));
    }

    {
        if (showSplash)
        {
            setSplashStatus(L"Applying directory cache settings...");
        }
        Debug::Perf::Scope perf(L"App.Startup.DirectoryInfoCache.ApplySettings");
        DirectoryInfoCache::GetInstance().ApplySettings(g_settings);
    }

#ifdef ENABLE_TESTS
    if (runHeadlessCompareSelfTest)
    {
        SelfTest::SelfTestSuiteResult compareResult;
        Debug::Info(L"CompareSelfTest: running (headless)");
        SelfTest::InitSelfTestRun(g_selfTestOptions);
        SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, L"CompareSelfTest: begin");
        SelfTest::AppendSelfTestTrace(L"CompareSelfTest: begin");
        g_selfTestExitCode |= RunCompareDirectoriesSelfTestPlan(g_selfTestOptions, &compareResult) ? 0 : 1;
        RecordSelfTestSuite(compareResult);
        if (g_selfTestExitCode != 0)
        {
            SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, L"CompareSelfTest: FAIL");
            SelfTest::AppendSelfTestTrace(L"CompareSelfTest: FAIL");
            if (! compareResult.failureMessage.empty())
            {
                SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, compareResult.failureMessage);
                SelfTest::AppendSelfTestTrace(compareResult.failureMessage);
            }
        }
        else
        {
            SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, L"CompareSelfTest: PASS");
            SelfTest::AppendSelfTestTrace(L"CompareSelfTest: PASS");
        }
        TraceSelfTestExitCode(L"CompareSelfTest: end", g_selfTestExitCode);
        FinalizeSelfTestRun();

        FileSystemPluginManager::GetInstance().Shutdown(g_settings);
        ViewerPluginManager::GetInstance().Shutdown(g_settings);

        startupPerf->SetHr(S_OK);
        startupPerf.reset();
        return g_selfTestExitCode;
    }
#endif

    // Perform application initialization:
    std::optional<HWND> hWnd;
    {
        if (showSplash)
        {
            setSplashStatus(L"Creating main window...");
        }
#ifdef ENABLE_TESTS
        if (g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest)
        {
            SelfTest::AppendSelfTestTrace(L"RunApplication: InitInstance begin");
        }
#endif
        Debug::Perf::Scope perf(L"App.Startup.InitInstance");
        hWnd = InitInstance(hInstance, nCmdShow);
        perf.SetHr(hWnd.has_value() ? S_OK : E_FAIL);
    }
#ifdef ENABLE_TESTS
    if (g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest)
    {
        SelfTest::AppendSelfTestTrace(hWnd.has_value() ? L"RunApplication: InitInstance returned hwnd" : L"RunApplication: InitInstance returned null");
    }
#endif
    if (! hWnd)
    {
        startupPerf->SetHr(E_FAIL);
        return FALSE;
    }

    wil::unique_haccel hAccelTable;
    {
        if (showSplash)
        {
            setSplashStatus(L"Loading menu accelerators...");
        }
#ifdef ENABLE_TESTS
        if (g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest)
        {
            SelfTest::AppendSelfTestTrace(L"RunApplication: LoadAccelerators begin");
        }
#endif
        Debug::Perf::Scope perf(L"App.Startup.LoadAccelerators");
        hAccelTable.reset(Localization::LoadAcceleratorsResource(hInstance, MAKEINTRESOURCEW(IDC_REDSALAMANDER)));
        perf.SetHr(hAccelTable ? S_OK : E_FAIL);
    }
#ifdef ENABLE_TESTS
    if (g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest)
    {
        SelfTest::AppendSelfTestTrace(L"RunApplication: entering message loop");
    }
#endif

    startupPerf->SetHr(S_OK);
    startupPerf.reset();

    MSG msg;
    bool altDown                  = false;
    bool altUsed                  = false;
    uint32_t functionBarModifiers = 0;
    // Main message loop:
    while (GetMessage(&msg, nullptr, 0, 0))
    {
        const HWND root                   = msg.hwnd ? GetAncestor(msg.hwnd, GA_ROOT) : nullptr;
        const bool isMainWindowMessage    = (root == *hWnd);
        const bool isCompareWindowMessage = IsCompareDirectoriesWindowMessageRoot(root);
        if (isMainWindowMessage && msg.message == WM_MOUSEMOVE && g_hFolderWindow.load(std::memory_order_acquire))
        {
            static_cast<void>(GetFolderWindow().HandlePanePointerFocus(msg.hwnd));
        }
        const HWND floatingTerminalWindow          = GetFloatingTerminalWindowHandle();
        const bool isFloatingTerminalWindowMessage = floatingTerminalWindow != nullptr && root == floatingTerminalWindow;
        const bool terminalInputTarget = IsFloatingTerminalInputTarget(msg.hwnd) || (isMainWindowMessage && g_hFolderWindow.load(std::memory_order_acquire) &&
                                                                                     GetFolderWindow().IsTerminalInputTarget(msg.hwnd));
        if ((msg.message == WM_ACTIVATEAPP && msg.wParam == FALSE) || (terminalInputTarget && msg.message == WM_KILLFOCUS))
        {
            g_consumedTerminalKey.reset();
        }
        TraceFindFilesApplicationLoopMessage(msg, root, L"dequeue");

        if (terminalInputTarget && WndMsg::IsTerminalQuestionKeyMessage(msg))
        {
            // The live DxUi child owns its keys ahead of alert dismissal and app shortcuts.
            g_consumedTerminalKey.reset();
            TranslateMessage(&msg);
            DispatchMessage(&msg);
            continue;
        }

        if ((msg.message == WM_SYSKEYDOWN || msg.message == WM_KEYDOWN) && msg.wParam == static_cast<WPARAM>(VK_ESCAPE))
        {
            // Host alerts are closable by design when request.closable==TRUE (see Common/PlugInterfaces/Host.h).
            // Modeless overlay windows don't take focus, so route Esc explicitly.
            if (TryDismissAlertOverlaysOnEscape(root))
            {
                continue;
            }
        }

        const HWND prefsDialog = GetPreferencesDialogHandle();
        if (prefsDialog && root == prefsDialog)
        {
            if (IsDialogMessageW(prefsDialog, &msg))
            {
                continue;
            }
        }
        const HWND connectionsDialog = GetConnectionManagerDialogHandle();
        if (connectionsDialog && root == connectionsDialog)
        {
            if (IsDialogMessageW(connectionsDialog, &msg))
            {
                continue;
            }
        }

        if (terminalInputTarget)
        {
            altDown = false;
            altUsed = false;
        }
        if (g_mainMenuHandle && ! terminalInputTarget)
        {
            if (isMainWindowMessage)
            {
                if ((msg.message == WM_SYSKEYDOWN || msg.message == WM_KEYDOWN) && msg.wParam == VK_MENU)
                {
                    altDown = true;
                    altUsed = false;
                }
                else if (altDown)
                {
                    if (msg.message == WM_SYSCHAR && msg.wParam != VK_MENU)
                    {
                        altUsed = true;

                        EnsureMenuHandles(*hWnd);
                        UpdatePaneMenuChecks();
                        if (! g_menuBarVisible)
                        {
                            g_menuBarTemporarilyShown = true;
                            AdjustLayout(*hWnd);
                        }
                        if (GetMainMenuBarHost().ActivateMnemonic(static_cast<wchar_t>(msg.wParam)))
                        {
                            altDown = false;
                            altUsed = false;
                            continue;
                        }
                    }
                    else if ((msg.message == WM_SYSKEYDOWN || msg.message == WM_KEYDOWN || msg.message == WM_CHAR) && msg.wParam != VK_MENU)
                    {
                        altUsed = true;
                    }
                    else if ((msg.message == WM_SYSKEYUP || msg.message == WM_KEYUP) && msg.wParam == VK_MENU)
                    {
                        if (! altUsed)
                        {
                            EnsureMenuHandles(*hWnd);
                            UpdatePaneMenuChecks();
                            if (! g_menuBarVisible)
                            {
                                g_menuBarTemporarilyShown = true;
                            }
                            AdjustLayout(*hWnd);
                            static_cast<void>(GetMainMenuBarHost().FocusFirstItem());

                            altDown = false;
                            altUsed = false;
                            continue;
                        }

                        altDown = false;
                        altUsed = false;
                    }
                }
            }
            else if ((msg.message == WM_SYSKEYUP || msg.message == WM_KEYUP) && msg.wParam == VK_MENU)
            {
                altDown = false;
                altUsed = false;
            }
        }

        if (isMainWindowMessage && ! terminalInputTarget && g_hFolderWindow.load(std::memory_order_acquire))
        {
            const uint32_t currentModifiers = GetCurrentShortcutModifiers();
            if (currentModifiers != functionBarModifiers)
            {
                functionBarModifiers = currentModifiers;
                GetFolderWindow().SetFunctionBarModifiers(currentModifiers);
            }

            const uint32_t vk = static_cast<uint32_t>(msg.wParam);
            if ((msg.message == WM_KEYDOWN || msg.message == WM_SYSKEYDOWN) && vk >= VK_F1 && vk <= VK_F12)
            {
                CancelFunctionBarPressedKeyClearTimer(*hWnd);
                SetFunctionBarPressedKeyState(vk);
            }
            else if ((msg.message == WM_KEYUP || msg.message == WM_SYSKEYUP) && vk >= VK_F1 && vk <= VK_F12)
            {
                if (g_functionBarPressedKey.has_value() && g_functionBarPressedKey.value() == vk)
                {
                    ScheduleFunctionBarPressedKeyClear(*hWnd, vk);
                }
            }
        }

        if (isMainWindowMessage && ! terminalInputTarget && g_hFolderWindow.load(std::memory_order_acquire))
        {
            const uint32_t vk = static_cast<uint32_t>(msg.wParam);
            if (msg.message == WM_KEYDOWN || msg.message == WM_SYSKEYDOWN)
            {
                if (GetFolderWindow().HandleViewWidthAdjustKey(vk))
                {
                    continue;
                }

                if (vk == static_cast<uint32_t>(VK_ESCAPE) && g_fullScreenState.active)
                {
                    ToggleFullScreen(*hWnd);
                    continue;
                }
            }
        }

        const bool editFocused = (isMainWindowMessage || isCompareWindowMessage) && IsEditControlFocused();
        if ((isMainWindowMessage || isCompareWindowMessage) && editFocused)
        {
            const uint32_t vk = static_cast<uint32_t>(msg.wParam);
            if ((msg.message == WM_KEYDOWN || msg.message == WM_SYSKEYDOWN) && vk == static_cast<uint32_t>(VK_F1))
            {
                const uint32_t modifiers = GetCurrentShortcutModifiers();
                if (modifiers == 0u)
                {
                    const std::optional<std::wstring_view> commandOpt = g_shortcutManager.FindFunctionBarCommand(vk, modifiers);
                    if (commandOpt.has_value() && CanonicalizeCommandId(commandOpt.value()) == L"cmd/app/showShortcuts")
                    {
                        static_cast<void>(DispatchShortcutCommand(*hWnd, commandOpt.value(), RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut));
                        continue;
                    }
                }
            }
        }

        if (TryConsumeTerminalKeyUp(msg))
        {
            continue;
        }

        if (terminalInputTarget && TryHandleTerminalShortcutKeyDown(isFloatingTerminalWindowMessage ? root : *hWnd, msg.hwnd, msg))
        {
            continue;
        }

        if ((isMainWindowMessage || isCompareWindowMessage || isFloatingTerminalWindowMessage) && ! editFocused && ! terminalInputTarget &&
            TryHandleApplicationShortcutKeyDown(*hWnd, msg))
        {
            continue;
        }

        if (isMainWindowMessage && ! editFocused && ! terminalInputTarget && TryReclaimMainFolderViewFocusOnEscape(*hWnd, msg))
        {
            continue;
        }

        if (isMainWindowMessage && ! editFocused && ! terminalInputTarget)
        {
            if (TryHandleShortcutKeyDown(*hWnd, msg))
            {
                continue;
            }

            if (TryHandleFolderViewShortcutKeyDown(*hWnd, msg))
            {
                continue;
            }
        }
        else if (isCompareWindowMessage && ! editFocused)
        {
            if (TryHandleCompareWindowShortcutKeyDown(*hWnd, root, msg))
            {
                continue;
            }

            if (TryHandleCompareWindowFolderViewShortcutKeyDown(*hWnd, root, msg))
            {
                continue;
            }
        }

        if (terminalInputTarget || ! isMainWindowMessage || editFocused || ! TranslateAccelerator(*hWnd, hAccelTable.get(), &msg))
        {
            TraceFindFilesApplicationLoopMessage(msg, root, L"dispatch");
            TranslateMessage(&msg);
            DispatchMessage(&msg);
        }
    }

    const int exitCode = static_cast<int>(msg.wParam);
#ifdef ENABLE_TESTS
    if (g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest)
    {
        SelfTest::AppendSelfTestTrace(std::format(L"RunApplication: message loop exit={}", exitCode));
        FinalizeSelfTestRun();
    }
#endif
    return exitCode;
}

namespace
{
[[nodiscard]] bool ConfigureSafeDllSearchDirectories() noexcept
{
    if (::SetDefaultDllDirectories(LOAD_LIBRARY_SEARCH_SYSTEM32 | LOAD_LIBRARY_SEARCH_APPLICATION_DIR) != FALSE)
    {
        return true;
    }

    Debug::ErrorWithLastError(L"wWinMain: failed to configure safe DLL search directories");
    return false;
}

void BuildFatalExceptionMessage(HINSTANCE hInstance, const wchar_t* exceptionName, DWORD exceptionCode, wchar_t* outMessage, size_t outMessageChars) noexcept
{
    if (! outMessage || outMessageChars == 0)
    {
        return;
    }
    outMessage[0] = L'\0';

    const std::wstring msg = FormatStringResource(hInstance, IDS_FATAL_EXCEPTION_FMT, exceptionName, static_cast<unsigned>(exceptionCode));
    if (! msg.empty())
    {
        static_cast<void>(wcsncpy_s(outMessage, outMessageChars, msg.c_str(), _TRUNCATE));
        return;
    }

    const std::ptrdiff_t maxChars = static_cast<std::ptrdiff_t>(outMessageChars - 1);
    const auto r = std::format_to_n(outMessage, maxChars, L"Fatal Exception ({0}, 0x{1:08X}).", exceptionName, static_cast<unsigned>(exceptionCode));
    const std::ptrdiff_t written             = (r.size < 0) ? 0 : ((r.size > maxChars) ? maxChars : r.size);
    outMessage[static_cast<size_t>(written)] = L'\0';
}
} // namespace

namespace
{
int HandleRedMonitorCommand(const wchar_t* raw) noexcept
{
    const std::wstring_view command = raw ? raw : L"";
    if (command == L"--redmonitor-probe")
    {
        const ULONGLONG start = GetTickCount64();
        while (! Debug::detail::IsDebugEtwEnabled() && GetTickCount64() - start < 2000)
            Sleep(10);
        if (! Debug::detail::IsDebugEtwEnabled())
            return 2;
        const auto info = Debug::detail::BuildInfoParam(Debug::InfoParam::Type::Warning);
        return Debug::detail::EmitEtwEvent(info, L"diagnostic probe \u00e9\u65e5\U0001F642") ? 0 : 2;
    }
    try
    {
        if (RedMonitor::IsViewerCommand(command))
            return RedMonitor::LaunchInstalledViewer() == ERROR_SUCCESS ? 0 : 1;
#if defined(_DEBUG)
        if (RedMonitor::IsOrdinaryStartup(command))
        {
            (void)TrySubmitThreadpoolCallback(
                [](PTP_CALLBACK_INSTANCE, void*) noexcept
            {
                try
                {
                    (void)RedMonitor::LaunchInstalledViewer();
                }
                catch (const std::bad_alloc&)
                {
                    std::terminate();
                }
                catch (const std::exception&)
                { /* Optional helper failure never blocks the app. */
                }
            },
                nullptr,
                nullptr);
        }
#endif
        return -1;
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        return 1;
    }
}
} // namespace

int APIENTRY wWinMain(_In_ HINSTANCE hInstance, [[maybe_unused]] _In_opt_ HINSTANCE hPrevInstance, [[maybe_unused]] _In_ LPWSTR lpCmdLine, _In_ int nCmdShow)
{
    if (! ConfigureSafeDllSearchDirectories())
    {
        return 1;
    }

    if (! Common::MinimumOsVersion::EnsureCurrentWindowsVersionSupported(nullptr))
    {
        return 1;
    }

    const int monitorCommand = HandleRedMonitorCommand(lpCmdLine);
    if (monitorCommand >= 0)
        return monitorCommand;

    // Use SEH to catch all exceptions (no C++ objects in this scope)
    __try
    {
        return RunApplication(hInstance, nCmdShow);
    }
    __except (CrashHandler::WriteDumpForException(GetExceptionInformation()))
    {
        // Handle all exceptions including SEH exceptions
        const DWORD exceptionCode    = GetExceptionCode();
        const wchar_t* exceptionName = exception::GetExceptionName(exceptionCode);
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            wchar_t exceptionTrace[160]{};
            if (SUCCEEDED(StringCchPrintfW(exceptionTrace,
                                           std::size(exceptionTrace),
                                           L"wWinMain: unhandled exception code=0x%08X name=%s",
                                           static_cast<unsigned>(exceptionCode),
                                           exceptionName ? exceptionName : L"unknown")))
            {
                SelfTest::AppendSelfTestTrace(exceptionTrace);
            }
            else
            {
                SelfTest::AppendSelfTestTrace(L"wWinMain: unhandled exception");
            }

            RecordSelfTestUnhandledExceptionCrash(exceptionCode, exceptionName);
        }
#endif
        wchar_t errorMsg[512]{};
        BuildFatalExceptionMessage(hInstance, exceptionName, exceptionCode, errorMsg, std::size(errorMsg));
        OutputDebugStringW(errorMsg);

        wchar_t caption[256]{};
        const int captionLength = LoadStringW(hInstance, IDS_FATAL_ERROR_CAPTION, caption, static_cast<int>(std::size(caption)));
        ShowFatalErrorDialog(nullptr, captionLength > 0 ? caption : L"", errorMsg);

        return -1;
    }
}

// Saves instance handle and creates main window
std::optional<HWND> InitInstance(HINSTANCE hInstance, int nCmdShow)
{
    g_hInstance = hInstance; // Store instance handle in our global variable
    g_mainWindowCloseCommitted.store(false, std::memory_order_release);
    HostResetPromptShutdown();

#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"InitInstance: begin");
    }
#endif

    std::wstring szWindowClass(MAX_LOADSTRING, L'\0');
    LoadStringW(hInstance, IDC_REDSALAMANDER, szWindowClass.data(), MAX_LOADSTRING);

    WNDCLASSEXW wcex{};
    wcex.cbSize        = sizeof(WNDCLASSEX);
    wcex.style         = CS_HREDRAW | CS_VREDRAW;
    wcex.lpfnWndProc   = WndProc;
    wcex.cbClsExtra    = 0;
    wcex.cbWndExtra    = 0;
    wcex.hInstance     = hInstance;
    wcex.hIcon         = LoadIcon(hInstance, MAKEINTRESOURCE(IDI_REDSALAMANDER));
    wcex.hCursor       = LoadCursor(nullptr, IDC_ARROW);
    wcex.hbrBackground = reinterpret_cast<HBRUSH>(COLOR_WINDOW + 1);
    wcex.lpszMenuName  = nullptr;
    wcex.lpszClassName = szWindowClass.c_str();
    wcex.hIconSm       = LoadIcon(wcex.hInstance, MAKEINTRESOURCE(IDI_SMALL));

    ATOM atom = 0;
    {
        Debug::Perf::Scope perf(L"App.Startup.InitInstance.RegisterClassExW");
        perf.SetDetail(szWindowClass);
        atom = RegisterClassExW(&wcex);
        perf.SetHr(atom ? S_OK : HRESULT_FROM_WIN32(GetLastError()));
    }
    if (! atom)
    {
        Debug::ErrorWithLastError(L"RegisterClassExW failed");
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(std::format(L"InitInstance: RegisterClassExW failed gle={}", GetLastError()));
        }
#endif
        return std::nullopt;
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"InitInstance: RegisterClassExW ok");
    }
#endif

    std::wstring szTitle = LoadEmbeddedStringResource(hInstance, IDS_APP_TITLE);

    wil::unique_hwnd hWnd;
    {
        Debug::Perf::Scope perf(L"App.Startup.InitInstance.CreateWindowW");
        perf.SetDetail(szTitle);
        hWnd.reset(CreateWindowW(szWindowClass.c_str(),
                                 szTitle.c_str(),
                                 WS_OVERLAPPEDWINDOW,
                                 CW_USEDEFAULT,
                                 CW_USEDEFAULT,
                                 CW_USEDEFAULT,
                                 CW_USEDEFAULT,
                                 nullptr,
                                 nullptr,
                                 hInstance,
                                 nullptr));
        perf.SetHr(hWnd ? S_OK : HRESULT_FROM_WIN32(GetLastError()));
    }

    if (! hWnd)
    {
        Debug::ErrorWithLastError(L"CreateWindowW failed");
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(std::format(L"InitInstance: CreateWindowW failed gle={}", GetLastError()));
        }
#endif
        return std::nullopt;
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(std::format(L"InitInstance: CreateWindowW ok hwnd=0x{:X}", reinterpret_cast<uintptr_t>(hWnd.get())));
    }
#endif

    StartupMetrics::MarkFirstWindowCreated(kMainWindowId);

    int showCmd = nCmdShow;
    {
        Debug::Perf::Scope perf(L"App.Startup.InitInstance.RestoreWindowPlacement");
        perf.SetDetail(kMainWindowId);

        const auto it = g_settings.windows.find(kMainWindowId);
        if (it != g_settings.windows.end())
        {
            const UINT dpi                                     = GetDpiForWindow(hWnd.get());
            const Common::Settings::WindowPlacement normalized = Common::Settings::NormalizeWindowPlacement(it->second, dpi);

            SetWindowPos(hWnd.get(),
                         nullptr,
                         normalized.bounds.x,
                         normalized.bounds.y,
                         normalized.bounds.width,
                         normalized.bounds.height,
                         SWP_NOZORDER | SWP_NOACTIVATE);

            if (normalized.state == Common::Settings::WindowState::Maximized)
            {
                showCmd = SW_MAXIMIZE;
            }
            else
            {
                showCmd = SW_SHOWNORMAL;
            }
        }
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"InitInstance: window placement restored");
    }
#endif

    if (SplashScreen::Exist())
    {
        SplashScreen::SetOwner(hWnd.get());
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"InitInstance: splash owner set");
    }
#endif

    {
        Debug::Perf::Scope perf(L"App.Startup.InitInstance.ShowUpdateWindow");
        perf.SetValue0(static_cast<uint64_t>(showCmd));

#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(L"InitInstance: ShowWindow begin");
        }
#endif
        ShowWindow(hWnd.get(), showCmd);
        GetMainMenuBarHost().UpdateLayout();
        if (const HWND menuBarWindow = GetMainMenuBarHost().GetHwnd(); menuBarWindow && IsWindowVisible(menuBarWindow) != FALSE)
        {
            RedrawWindow(menuBarWindow, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW | RDW_ERASE);
        }
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(L"InitInstance: ShowWindow ok");
            SelfTest::AppendSelfTestTrace(L"InitInstance: UpdateWindow begin");
        }
#endif
#ifdef ENABLE_TESTS
        if (! IsRunningAnySelfTest())
#endif
        {
            UpdateWindow(hWnd.get());
        }
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(L"InitInstance: UpdateWindow skipped for selftest");
        }
#endif
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"InitInstance: ShowWindow/UpdateWindow ok");
    }
#endif
#ifdef ENABLE_TESTS
    if (! IsRunningAnySelfTest())
#endif
    {
        const HRESULT restoreHr = RestoreFloatingTerminalWindowAfterStartup(hWnd.get(), g_settings, ResolveConfiguredTheme());
        if (FAILED(restoreHr))
        {
            Debug::Warning(L"Floating terminal restore failed (hr=0x{:08X})", static_cast<unsigned long>(restoreHr));
        }
    }
    static_cast<void>(PostMessageW(hWnd.get(), WndMsg::kAppStartupInputReady, 0, 0));

    {
        Debug::Perf::Scope perf(L"App.Startup.InitInstance.QueueIconCacheWarm");
        const BOOL queued = TrySubmitThreadpoolCallback(
            [](PTP_CALLBACK_INSTANCE /*instance*/, void* /*context*/) noexcept { IconCache::GetInstance().WarmCommonExtensions(); }, nullptr, nullptr);
        perf.SetHr(queued ? S_OK : E_FAIL);
    }

#ifdef ENABLE_TESTS
    DBGOUT_INFO(L"RedSalamander started, version {}\n", VERSINFO_VERSION);

    int argc = 0;
    wil::unique_hlocal_ptr<wchar_t*> argv(::CommandLineToArgvW(::GetCommandLineW(), &argc));
    for (int i = 0; argv && i < argc; ++i)
    {
        const wchar_t* arg = argv.get()[i];
        DBGOUT_ERROR(L"  argv[{}] = ({})\n", i, arg ? arg : L"(null)");
    }

    // for (int j = 0; j < 1000; j++)
    //{
    //     DBGOUT_WARNING(L"  len ({})\n", j);
    // }

#endif

    return hWnd.release();
}

static void AdjustLayout(HWND hWnd)
{
    const HWND folderWindow = g_hFolderWindow.load(std::memory_order_acquire);
    if (! hWnd)
    {
        return;
    }

    RECT client{};
    if (! GetClientRect(hWnd, &client))
    {
        return;
    }

    const int width  = client.right - client.left;
    const int height = client.bottom - client.top;
    GetMainMenuBarHost().UpdateLayout();

    if (! folderWindow)
    {
        return;
    }

    const int menuBarHeight = (g_menuBarVisible || g_menuBarTemporarilyShown) ? GetMainMenuBarHost().GetVisibleHeightPx() : 0;
    MoveWindow(folderWindow, client.left, client.top + menuBarHeight, width, (std::max)(0, height - menuBarHeight), TRUE);
}

static void ApplyAppTheme(HWND hWnd)
{
    const AppTheme theme    = ResolveConfiguredTheme();
    const bool windowActive = GetActiveWindow() == hWnd;
    ApplyTitleBarTheme(hWnd, theme, windowActive);
    ApplyWindowBackdropTheme(hWnd, theme, WindowBackdropTarget::Primary);

    MessageBoxTheme messageBoxTheme{};
    messageBoxTheme.enabled      = true;
    messageBoxTheme.useDarkMode  = theme.dark;
    messageBoxTheme.highContrast = theme.highContrast;
    messageBoxTheme.background   = theme.windowBackground;
    messageBoxTheme.text         = theme.menu.text;
    SetDefaultMessageBoxTheme(messageBoxTheme);

    if (g_hFolderWindow.load(std::memory_order_acquire))
    {
        GetFolderWindow().ApplyTheme(theme);
    }

    UpdateShortcutsWindowTheme(theme);
    UpdateCommandPaletteWindowTheme(theme);
    UpdateFloatingTerminalWindowTheme(theme);
    UpdateConnectionManagerWindowsTheme(theme);
    UpdateConnectionCredentialPromptWindowsTheme(theme);
    UpdateCompareDirectoriesWindowsTheme(theme);
    UpdateBatchRenameWindowsTheme(theme);
    UpdateFindFilesWindowsTheme(theme);
    UpdatePreferencesWindowsTheme(theme);
    UpdatePluginConfigurationWindowsTheme(theme);

    UpdateThemeMenuChecks();
    GetMainMenuBarHost().SetTheme(theme);
    GetMainMenuBarHost().SyncMenuModel();
    SendMessageW(hWnd, WM_SIZE, 0, 0);
    RedrawWindow(hWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_FRAME | RDW_ERASE | RDW_ALLCHILDREN);

    if (const HWND prefs = GetPreferencesDialogHandle(); prefs && IsWindow(prefs))
    {
        PostMessageW(prefs, WM_THEMECHANGED, 0, 0);
    }
}

[[nodiscard]] std::wstring ResolveThemeCycleDisplayName(std::wstring_view themeId);

[[nodiscard]] std::vector<RedSalamander::Ui::ThemeCycleOverlayTheme> BuildThemeCycleRing()
{
    constexpr std::array<std::wstring_view, 5> kBuiltInThemeIds = {
        std::wstring_view{L"builtin/system"},
        std::wstring_view{L"builtin/light"},
        std::wstring_view{L"builtin/dark"},
        std::wstring_view{L"builtin/rainbow"},
        std::wstring_view{L"builtin/highContrast"},
    };

    const CustomThemeGroups customThemes = CollectCustomThemeGroups();

    std::vector<RedSalamander::Ui::ThemeCycleOverlayTheme> ring;
    ring.reserve(kBuiltInThemeIds.size() + customThemes.fileThemes.size() + customThemes.settingsThemes.size());
    for (const std::wstring_view id : kBuiltInThemeIds)
    {
        ring.push_back(RedSalamander::Ui::ThemeCycleOverlayTheme{std::wstring(id), ResolveThemeCycleDisplayName(id)});
    }

    for (const auto* def : customThemes.fileThemes)
    {
        ring.push_back(RedSalamander::Ui::ThemeCycleOverlayTheme{def->id, ResolveThemeCycleDisplayName(def->id)});
    }
    for (const auto* def : customThemes.settingsThemes)
    {
        ring.push_back(RedSalamander::Ui::ThemeCycleOverlayTheme{def->id, ResolveThemeCycleDisplayName(def->id)});
    }

    return ring;
}

[[nodiscard]] std::wstring ResolveThemeCycleDisplayName(std::wstring_view themeId)
{
    if (themeId == L"builtin/system")
    {
        return LoadStringResource(nullptr, IDS_PREFS_THEMES_BASE_SYSTEM);
    }
    if (themeId == L"builtin/light")
    {
        return LoadStringResource(nullptr, IDS_PREFS_THEMES_BASE_LIGHT);
    }
    if (themeId == L"builtin/dark")
    {
        return LoadStringResource(nullptr, IDS_PREFS_THEMES_BASE_DARK);
    }
    if (themeId == L"builtin/rainbow")
    {
        return LoadStringResource(nullptr, IDS_PREFS_THEMES_BASE_RAINBOW);
    }
    if (themeId == L"builtin/highContrast")
    {
        return LoadStringResource(nullptr, IDS_PREFS_THEMES_BASE_HIGH_CONTRAST);
    }
    if (const Common::Settings::ThemeDefinition* const definition = FindThemeById(themeId); definition && ! definition->name.empty())
    {
        return definition->name;
    }
    return std::wstring(themeId);
}

[[nodiscard]] RedSalamander::Ui::ThemeCycleOverlayAccessibility BuildThemeCycleOverlayAccessibility(
    const RedSalamander::Ui::ThemeCycleOverlaySnapshot& snapshot)
{
    RedSalamander::Ui::ThemeCycleOverlayAccessibility accessibility{};
    if (snapshot.previousDisplayName.empty() && snapshot.nextDisplayName.empty())
    {
        accessibility.notification = FormatStringResource(nullptr, IDS_THEME_CYCLE_OVERLAY_UIA_CURRENT_ONLY, snapshot.currentDisplayName);
    }
    else
    {
        accessibility.notification = FormatStringResource(
            nullptr, IDS_THEME_CYCLE_OVERLAY_UIA_FULL, snapshot.currentDisplayName, snapshot.previousDisplayName, snapshot.nextDisplayName);
        accessibility.previousName = FormatStringResource(nullptr, IDS_THEME_CYCLE_OVERLAY_PREVIOUS_NAME, snapshot.previousDisplayName);
        accessibility.nextName     = FormatStringResource(nullptr, IDS_THEME_CYCLE_OVERLAY_NEXT_NAME, snapshot.nextDisplayName);
    }
    accessibility.currentName   = FormatStringResource(nullptr, IDS_THEME_CYCLE_OVERLAY_CURRENT_NAME, snapshot.currentDisplayName);
    accessibility.dismissAction = LoadStringResource(nullptr, IDS_THEME_CYCLE_OVERLAY_DISMISS_ACTION);
    accessibility.dismissHelp   = LoadStringResource(nullptr, IDS_THEME_CYCLE_OVERLAY_DISMISS_HELP);
    return accessibility;
}

[[nodiscard]] bool IsThemeCycleOverlaySource(RedSalamander::Ui::CommandInvocationSource source) noexcept
{
    return source == RedSalamander::Ui::CommandInvocationSource::KeyboardShortcut || source == RedSalamander::Ui::CommandInvocationSource::ThemeMenu ||
           source == RedSalamander::Ui::CommandInvocationSource::FunctionBarPointer || source == RedSalamander::Ui::CommandInvocationSource::SelfTest;
}

[[nodiscard]] uint64_t NextThemeCycleOverlayGeneration() noexcept
{
    static uint64_t generation = 0u;
    return ++generation;
}

void ApplyThemeId(HWND hWnd, std::wstring_view themeId, bool preserveThemeCycleOverlay)
{
    if (! preserveThemeCycleOverlay)
    {
        GetThemeCycleOverlay().Hide();
    }
    g_settings.theme.currentThemeId = std::wstring(themeId);
    if (const auto* def = FindThemeById(themeId))
    {
        g_themeMode = ThemeModeFromThemeId(def->baseThemeId);
    }
    else
    {
        g_themeMode = ThemeModeFromThemeId(themeId);
    }

    ApplyAppTheme(hWnd);
}

void PresentThemeCycleOverlay(HWND hWnd, RedSalamander::Ui::ThemeCycleOverlaySnapshot snapshot, RedSalamander::Ui::ThemeCycleOverlayAccessibility accessibility)
{
    if (! hWnd || IsWindow(hWnd) == FALSE || IsWindowVisible(hWnd) == FALSE || IsWindowEnabled(hWnd) == FALSE || IsIconic(hWnd) != FALSE)
    {
        GetThemeCycleOverlay().Hide();
        return;
    }

    const AppTheme theme = ResolveConfiguredTheme();
    const HRESULT hr     = GetThemeCycleOverlay().Show(hWnd, MakeAppThemeDxPalette(theme), std::move(snapshot), std::move(accessibility));
    if (FAILED(hr))
    {
        Debug::Warning(L"Theme cycle overlay could not be presented (hr=0x{:08X}).", static_cast<unsigned>(hr));
    }
}

void SelectAdjacentTheme(HWND hWnd, int direction, RedSalamander::Ui::CommandInvocationSource source)
{
    const auto inputAcceptedAt                                        = std::chrono::steady_clock::now();
    const std::vector<RedSalamander::Ui::ThemeCycleOverlayTheme> ring = BuildThemeCycleRing();
    if (ring.empty())
    {
        GetThemeCycleOverlay().Hide();
        return;
    }

    const auto findTheme = [&](std::wstring_view id)
    { return std::find_if(ring.begin(), ring.end(), [id](const RedSalamander::Ui::ThemeCycleOverlayTheme& theme) { return theme.themeId == id; }); };

    auto currentIt = findTheme(g_settings.theme.currentThemeId);
    if (currentIt == ring.end())
    {
        const std::wstring fallbackThemeId = ThemeIdFromThemeMode(g_themeMode);
        currentIt                          = findTheme(fallbackThemeId);
    }

    const size_t currentIndex = currentIt != ring.end() ? static_cast<size_t>(std::distance(ring.begin(), currentIt)) : 0u;
    const size_t count        = ring.size();
    const size_t nextIndex    = direction >= 0 ? (currentIndex + 1u) % count : (currentIndex + count - 1u) % count;
    const RedSalamander::Ui::ThemeCycleDirection overlayDirection =
        direction >= 0 ? RedSalamander::Ui::ThemeCycleDirection::Next : RedSalamander::Ui::ThemeCycleDirection::Previous;
    RedSalamander::Ui::ThemeCycleOverlaySnapshot snapshot =
        RedSalamander::Ui::BuildThemeCycleOverlaySnapshot(ring, nextIndex, overlayDirection, NextThemeCycleOverlayGeneration(), inputAcceptedAt);
    RedSalamander::Ui::ThemeCycleOverlayAccessibility accessibility = BuildThemeCycleOverlayAccessibility(snapshot);
    const auto applyStartedAt                                       = std::chrono::steady_clock::now();
    ApplyThemeId(hWnd, ring[nextIndex].themeId, true);
    Debug::Perf::EmitDurationUs(L"theme.cycle.apply_us", Debug::Perf::ElapsedUs(applyStartedAt));

    if (IsThemeCycleOverlaySource(source))
    {
        PresentThemeCycleOverlay(hWnd, std::move(snapshot), std::move(accessibility));
    }
}

void SelectThemeTarget(HWND hWnd, std::wstring_view themeId, RedSalamander::Ui::CommandInvocationSource source)
{
    if (themeId == g_settings.theme.currentThemeId)
    {
        return;
    }

    if (! IsThemeCycleOverlaySource(source))
    {
        ApplyThemeId(hWnd, themeId);
        return;
    }

    const auto inputAcceptedAt                                        = std::chrono::steady_clock::now();
    const std::vector<RedSalamander::Ui::ThemeCycleOverlayTheme> ring = BuildThemeCycleRing();
    const auto target =
        std::find_if(ring.begin(), ring.end(), [themeId](const RedSalamander::Ui::ThemeCycleOverlayTheme& theme) { return theme.themeId == themeId; });
    if (target == ring.end())
    {
        ApplyThemeId(hWnd, themeId);
        return;
    }

    const size_t selectedIndex                            = static_cast<size_t>(std::distance(ring.begin(), target));
    RedSalamander::Ui::ThemeCycleOverlaySnapshot snapshot = RedSalamander::Ui::BuildThemeCycleOverlaySnapshot(
        ring, selectedIndex, RedSalamander::Ui::ThemeCycleDirection::Direct, NextThemeCycleOverlayGeneration(), inputAcceptedAt);
    RedSalamander::Ui::ThemeCycleOverlayAccessibility accessibility = BuildThemeCycleOverlayAccessibility(snapshot);
    const auto applyStartedAt                                       = std::chrono::steady_clock::now();
    ApplyThemeId(hWnd, ring[selectedIndex].themeId, true);
    Debug::Perf::EmitDurationUs(L"theme.cycle.apply_us", Debug::Perf::ElapsedUs(applyStartedAt));
    PresentThemeCycleOverlay(hWnd, std::move(snapshot), std::move(accessibility));
}

[[nodiscard]] bool HasOpenItemPropertiesWindow() noexcept
{
    const HWND props = FindWindowW(kItemPropertiesWindowClassName, nullptr);
    return props && IsWindow(props);
}

void ApplyCurrentSettingsToRunningApp(HWND hWnd) noexcept
{
    GetFolderWindow().ApplyFileOperationSettings();
    if (! hWnd)
    {
        return;
    }

    Localization::ApplyLanguagePreference(GetLanguagePreferenceFromSettings(g_settings));
    UpdateThemeModeFromCurrentSettings();
    if (! ReloadLocalizedMainMenu(hWnd, true))
    {
        EnsureMenuHandles(hWnd);
        RebuildThemeMenuDynamicItems(hWnd);
    }
    ApplyAppTheme(hWnd);

    const Common::Settings::MainMenuState menu = g_settings.mainMenu.value_or(Common::Settings::MainMenuState{});

    if (menu.menuBarVisible != g_menuBarVisible)
    {
        g_menuBarVisible          = menu.menuBarVisible;
        g_menuBarTemporarilyShown = false;
    }

    if (menu.functionBarVisible != g_functionBarVisible)
    {
        g_functionBarVisible = menu.functionBarVisible;
        GetFolderWindow().SetFunctionBarVisible(g_functionBarVisible);
    }

    UpdatePaneMenuChecks();
    GetMainMenuBarHost().SyncMenuModel();
    AdjustLayout(hWnd);

    DirectoryInfoCache::GetInstance().ApplySettings(g_settings);

    if (g_hFolderWindow.load(std::memory_order_acquire))
    {
        const Common::Settings::FolderPane* leftSettings  = nullptr;
        const Common::Settings::FolderPane* rightSettings = nullptr;
        uint32_t folderHistoryMax                         = 20u;
        bool showHiddenFiles                              = true;
        bool showSystemFiles                              = true;

        if (g_settings.folders)
        {
            const auto& folders = *g_settings.folders;
            folderHistoryMax    = folders.historyMax;
            showHiddenFiles     = folders.showHiddenFiles;
            showSystemFiles     = folders.showSystemFiles;

            for (const auto& item : folders.items)
            {
                if (item.slot == kLeftPaneSlot)
                {
                    leftSettings = &item;
                }
                else if (item.slot == kRightPaneSlot)
                {
                    rightSettings = &item;
                }
            }
        }

        folderHistoryMax = std::clamp(folderHistoryMax, 1u, 50u);
        GetFolderWindow().SetFolderHistoryMax(folderHistoryMax);
        GetFolderWindow().SetShowHiddenFiles(showHiddenFiles);
        GetFolderWindow().SetShowSystemFiles(showSystemFiles);

        auto applyPane = [&](FolderWindow::Pane pane, const Common::Settings::FolderPane* settingsPane)
        {
            FolderView::DisplayMode displayMode     = FolderView::DisplayMode::Brief;
            FolderView::SortBy sortBy               = FolderView::SortBy::Name;
            FolderView::SortDirection sortDirection = FolderView::SortDirection::Ascending;
            bool fileExtensionsVisible              = true;
            bool navigationBarVisible               = true;
            bool filterBarVisible                   = false;
            bool statusBarVisible                   = true;
            uint32_t thumbnailSizeDip               = Common::Settings::Thumbnail::kDefaultSizeDip;

            if (settingsPane)
            {
                displayMode           = DisplayModeFromSettings(settingsPane->view.display);
                sortBy                = SortByFromSettings(settingsPane->view.sortBy);
                sortDirection         = SortDirectionFromSettings(settingsPane->view.sortDirection);
                fileExtensionsVisible = settingsPane->view.fileExtensionsVisible;
                thumbnailSizeDip      = settingsPane->view.thumbnailSizeDip;
                if (settingsPane->view.thumbnailsVisible)
                {
                    displayMode = FolderView::DisplayMode::Thumbnails;
                }
                navigationBarVisible = settingsPane->view.navigationBarVisible;
                filterBarVisible     = settingsPane->view.filterBarVisible;
                statusBarVisible     = settingsPane->view.statusBarVisible;
            }

            GetFolderWindow().SetFileExtensionsVisible(pane, fileExtensionsVisible);
            GetFolderWindow().SetNavigationBarVisible(pane, navigationBarVisible);
            GetFolderWindow().SetFilterBarVisible(pane, filterBarVisible);
            GetFolderWindow().SetStatusBarVisible(pane, statusBarVisible);
            GetFolderWindow().SetSort(pane, sortBy, sortDirection);
            GetFolderWindow().SetThumbnailSizeDip(pane, thumbnailSizeDip);
            GetFolderWindow().SetDisplayMode(pane, displayMode);
        };

        applyPane(FolderWindow::Pane::Left, leftSettings);
        applyPane(FolderWindow::Pane::Right, rightSettings);

        UpdatePaneMenuChecks();
    }

    ReloadShortcutsFromSettings();
    if (g_settings.shortcuts.has_value())
    {
        UpdateShortcutsWindowData(g_settings.shortcuts.value(), g_shortcutManager);
    }
}

void RefreshRunningPluginsFromSettings(HWND hWnd) noexcept
{
    if (! hWnd)
    {
        return;
    }

    struct PaneRestoreState final
    {
        FolderWindow::Pane pane = FolderWindow::Pane::Left;
        std::wstring pluginId;
        std::wstring pluginShortId;
        std::wstring instanceContext;
        std::optional<std::filesystem::path> folderPath;
    };

    const auto capturePane = [](FolderWindow::Pane pane) -> PaneRestoreState
    {
        return PaneRestoreState{.pane            = pane,
                                .pluginId        = std::wstring(GetFolderWindow().GetFileSystemPluginId(pane)),
                                .pluginShortId   = std::wstring(GetFolderWindow().GetFileSystemPluginShortId(pane)),
                                .instanceContext = std::wstring(GetFolderWindow().GetFileSystemInstanceContext(pane)),
                                .folderPath      = GetFolderWindow().GetCurrentPluginPath(pane)};
    };

    const FolderWindow::Pane activePane = GetFolderWindow().GetActivePane();
    const std::array paneRestoreStates{capturePane(FolderWindow::Pane::Left), capturePane(FolderWindow::Pane::Right)};

    GetFolderWindow().CloseAllViewers();
    GetFolderWindow().ReleaseFileSystemPluginsForRefresh();
    static_cast<void>(FileSystemPluginManager::GetInstance().Refresh(g_settings));
    static_cast<void>(ViewerPluginManager::GetInstance().Refresh(g_settings));
    static_cast<void>(GetFolderWindow().ReloadFileSystemPlugins());

    for (const PaneRestoreState& saved : paneRestoreStates)
    {
        const bool providerRestored = ! saved.pluginId.empty() && ! saved.pluginShortId.empty() &&
                                      OrdinalString::EqualsNoCase(GetFolderWindow().GetFileSystemPluginId(saved.pane), saved.pluginId) &&
                                      OrdinalString::EqualsNoCase(GetFolderWindow().GetFileSystemPluginShortId(saved.pane), saved.pluginShortId);
        if (providerRestored && saved.folderPath.has_value())
        {
            const std::filesystem::path displayPath =
                NavigationLocation::FormatHistoryPath(saved.pluginShortId, saved.instanceContext, saved.folderPath.value());
            GetFolderWindow().SetFolderPath(saved.pane, displayPath);
        }
        else if (GetFolderWindow().GetCurrentPath(saved.pane).has_value())
        {
            GetFolderWindow().CommandRefresh(saved.pane);
        }
    }
    GetFolderWindow().SetActivePane(activePane);
    RebuildPluginsMenuDynamicItems(hWnd);
}

[[nodiscard]] std::vector<std::wstring_view> CollectRuntimeSettingsWindowIds() noexcept
{
    std::vector<std::wstring_view> runtimeWindowIds;
    runtimeWindowIds.reserve(6);
    runtimeWindowIds.push_back(kMainWindowId);
    if (const HWND prefs = GetPreferencesDialogHandle(); prefs && IsWindow(prefs))
    {
        runtimeWindowIds.push_back(kPreferencesWindowId);
    }
    if (const HWND connections = GetConnectionManagerDialogHandle(); connections && IsWindow(connections))
    {
        runtimeWindowIds.push_back(kConnectionManagerWindowId);
    }
    if (const HWND shortcuts = GetShortcutsWindowHandle(); shortcuts && IsWindow(shortcuts))
    {
        runtimeWindowIds.push_back(kShortcutsWindowId);
    }
    if (const HWND findFiles = GetFindFilesWindowHandle(); findFiles && IsWindow(findFiles))
    {
        runtimeWindowIds.push_back(kFindFilesWindowId);
    }
    if (HasOpenItemPropertiesWindow())
    {
        runtimeWindowIds.push_back(kItemPropertiesWindowId);
    }
    return runtimeWindowIds;
}

[[nodiscard]] bool SettingsContainPanePath(const std::optional<Common::Settings::FoldersSettings>& folders,
                                           std::wstring_view slot,
                                           const std::optional<std::filesystem::path>& expected) noexcept
{
    if (! expected.has_value())
    {
        return true;
    }
    if (! folders.has_value())
    {
        return false;
    }

    for (const Common::Settings::FolderPane& pane : folders->items)
    {
        if (pane.slot == slot && pane.current == expected.value())
        {
            return true;
        }
    }
    return false;
}

[[nodiscard]] HRESULT LoadRereadAssociationsSettings(Common::Settings::Settings& settings) noexcept
{
#ifdef ENABLE_TESTS
    {
        const std::scoped_lock lock(g_debugRereadAssociationsMutex);
        if (g_debugRereadAssociationsSettingsOverride)
        {
            settings = *g_debugRereadAssociationsSettingsOverride;
            return S_OK;
        }
    }
#endif

    return Common::Settings::TryLoadSettingsNoRecovery(kAppId, settings);
}

#ifdef ENABLE_TESTS
void DebugPublishRereadAssociationsSnapshot(const RereadAssociationsDebugSnapshot& snapshot) noexcept
{
    const std::scoped_lock lock(g_debugRereadAssociationsMutex);
    g_debugRereadAssociationsSnapshot      = snapshot;
    g_debugRereadAssociationsSnapshotValid = true;
}
#endif

void RereadAssociations(HWND hWnd) noexcept
{
    Debug::Perf::Scope perf(L"rereadAssociations.total_us");

#ifdef ENABLE_TESTS
    RereadAssociationsDebugSnapshot snapshot{};
    snapshot.attempted                      = true;
    snapshot.leftRefreshCountBefore         = GetFolderWindow().DebugGetForceRefreshCount(FolderWindow::Pane::Left);
    snapshot.rightRefreshCountBefore        = GetFolderWindow().DebugGetForceRefreshCount(FolderWindow::Pane::Right);
    snapshot.associationIconCacheSizeBefore = DebugGetAssociationIconCacheSize();
#endif

    Common::Settings::Settings diskSettings;
    const HRESULT loadHr = LoadRereadAssociationsSettings(diskSettings);
#ifdef ENABLE_TESTS
    snapshot.hr     = loadHr;
    snapshot.loaded = (loadHr == S_OK);
#endif
    if (loadHr != S_OK)
    {
        perf.SetHr(loadHr);
        Debug::Warning(L"RereadAssociations: settings reload failed (hr=0x{:08X})", static_cast<unsigned long>(loadHr));
        SettingsHotReload::ShowInvalidReloadAlert(Common::Settings::GetSettingsPath(kAppId));
#ifdef ENABLE_TESTS
        DebugPublishRereadAssociationsSnapshot(snapshot);
#endif
        return;
    }

    const FolderWindow::Pane activePaneBefore                  = GetFolderWindow().GetActivePane();
    const std::optional<std::filesystem::path> liveLeftBefore  = GetFolderWindow().GetCurrentPath(FolderWindow::Pane::Left);
    const std::optional<std::filesystem::path> liveRightBefore = GetFolderWindow().GetCurrentPath(FolderWindow::Pane::Right);

    Common::Settings::Settings runtimeSettings = g_settings;
    CaptureRuntimeSettings(runtimeSettings, hWnd);
    Common::Settings::Settings mergedSettings =
        SettingsHotReload::MergeDiskSettingsWithRuntimeSession(diskSettings, runtimeSettings, CollectRuntimeSettingsWindowIds());
    if (! IsConfiguredThemeResolvable(mergedSettings))
    {
        const HRESULT themeHr = HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        perf.SetHr(themeHr);
        Debug::Warning(L"RereadAssociations: rejected settings because the selected theme graph is invalid.");
        SettingsHotReload::ShowInvalidReloadAlert(Common::Settings::GetSettingsPath(kAppId));
#ifdef ENABLE_TESTS
        snapshot.hr     = themeHr;
        snapshot.loaded = false;
        DebugPublishRereadAssociationsSnapshot(snapshot);
#endif
        return;
    }
    g_settings = std::move(mergedSettings);
    ShortcutDefaults::EnsureShortcutsInitialized(g_settings);

    SettingsHotReload::ClearInvalidReloadAlert();
    ApplyCurrentSettingsToRunningApp(hWnd);
    RefreshRunningPluginsFromSettings(hWnd);

    IconCache::GetInstance().Clear();
    IconCache::GetInstance().ClearAssociationCache();
#ifdef ENABLE_TESTS
    snapshot.associationIconCacheSizeAfterClear = DebugGetAssociationIconCacheSize();
#endif

    EnsureMenuHandles(hWnd);
    bool viewWithMenuRebuilt = false;
    bool editWithMenuRebuilt = false;
    bool userMenuRebuilt     = false;
    if (g_viewWithMenu)
    {
        RebuildFileActionMenuDynamicItems(g_viewWithMenu, true);
        viewWithMenuRebuilt = true;
    }
    if (g_editWithMenu)
    {
        RebuildFileActionMenuDynamicItems(g_editWithMenu, false);
        editWithMenuRebuilt = true;
    }
    if (g_userMenu)
    {
        RebuildUserMenuDynamicItems(g_userMenu);
        userMenuRebuilt = true;
    }
    if (g_newTemplateMenu)
    {
        RebuildShellNewTemplateMenuDynamicItems(g_newTemplateMenu);
    }
    UpdatePaneMenuChecks();
    GetMainMenuBarHost().SyncMenuModel();

    GetFolderWindow().CommandRefresh(FolderWindow::Pane::Left);
    GetFolderWindow().CommandRefresh(FolderWindow::Pane::Right);
    GetFolderWindow().SetActivePane(activePaneBefore);

    Common::Settings::SettingsFileStamp stamp{};
    if (Common::Settings::TryGetSettingsFileStamp(kAppId, stamp) == S_OK)
    {
        SettingsHotReload::MarkAppliedStamp(stamp);
    }
    SettingsHotReload::NotifyParticipants();

#ifdef ENABLE_TESTS
    snapshot.viewerActionCount               = g_settings.fileActions.viewers.actions.size();
    snapshot.editorActionCount               = g_settings.fileActions.editors.actions.size();
    snapshot.userMenuActionCount             = g_settings.userMenu.actions.size();
    snapshot.viewerExtensionMappingCount     = g_settings.fileActions.viewers.associations.size();
    snapshot.fileSystemExtensionMappingCount = g_settings.extensions.openWithFileSystemByExtension.size();
    snapshot.leftRefreshCountAfter           = GetFolderWindow().DebugGetForceRefreshCount(FolderWindow::Pane::Left);
    snapshot.rightRefreshCountAfter          = GetFolderWindow().DebugGetForceRefreshCount(FolderWindow::Pane::Right);
    snapshot.dynamicFileActionMenusRebuilt   = viewWithMenuRebuilt && editWithMenuRebuilt;
    snapshot.userMenuRebuilt                 = userMenuRebuilt;
    snapshot.pluginsRefreshed                = hWnd && IsWindow(hWnd) != FALSE;
    snapshot.runtimeFoldersPreserved         = SettingsContainPanePath(g_settings.folders, kLeftPaneSlot, liveLeftBefore) &&
                                               SettingsContainPanePath(g_settings.folders, kRightPaneSlot, liveRightBefore);
    DebugPublishRereadAssociationsSnapshot(snapshot);
#endif

    perf.SetValue0(static_cast<uint64_t>(g_settings.fileActions.viewers.associations.size()));
    perf.SetValue1(static_cast<uint64_t>(g_settings.fileActions.viewers.actions.size() + g_settings.fileActions.editors.actions.size() +
                                         g_settings.userMenu.actions.size()));
    perf.SetHr(S_OK);
}

LRESULT OnMainWindowSettingsFileChanged(HWND hWnd, LPARAM lParam) noexcept
{
    auto payload = TakeMessagePayload<SettingsHotReload::SettingsFileChangedPayload>(hWnd, WndMsg::kSettingsFileChanged, lParam);
    if (! payload || ! hWnd)
    {
        return 0;
    }

    const SettingsHotReload::ChangedSettingsLoadResult loadResult = SettingsHotReload::TryLoadChangedSettingsForNotification(*payload);
    switch (loadResult.status)
    {
        case SettingsHotReload::ChangedSettingsStatus::NoChange:
        case SettingsHotReload::ChangedSettingsStatus::Missing: return 0;
        case SettingsHotReload::ChangedSettingsStatus::Invalid:
            if (loadResult.stamp.has_value())
            {
                SettingsHotReload::MarkRejectedStamp(loadResult.stamp.value());
            }
            SettingsHotReload::ShowInvalidReloadAlert(Common::Settings::GetSettingsPath(kAppId));
            return 0;
        case SettingsHotReload::ChangedSettingsStatus::Error:
            Debug::Warning(L"SettingsHotReload: TryLoadChangedSettings failed (hr=0x{:08X})", static_cast<unsigned long>(loadResult.hr));
            return 0;
        case SettingsHotReload::ChangedSettingsStatus::Loaded: break;
    }

    Common::Settings::Settings runtimeSettings = g_settings;
    CaptureRuntimeSettings(runtimeSettings, hWnd);

    Common::Settings::Settings mergedSettings =
        SettingsHotReload::MergeDiskSettingsWithRuntimeSession(loadResult.settings, runtimeSettings, CollectRuntimeSettingsWindowIds());
    if (! IsConfiguredThemeResolvable(mergedSettings))
    {
        if (loadResult.stamp.has_value())
            SettingsHotReload::MarkRejectedStamp(loadResult.stamp.value());
        Debug::Warning(L"SettingsHotReload: rejected settings because the selected theme graph is invalid.");
        SettingsHotReload::ShowInvalidReloadAlert(Common::Settings::GetSettingsPath(kAppId));
        return 0;
    }
    g_settings = std::move(mergedSettings);
    ShortcutDefaults::EnsureShortcutsInitialized(g_settings);

    SettingsHotReload::ClearInvalidReloadAlert();
    ApplyCurrentSettingsToRunningApp(hWnd);
    RefreshRunningPluginsFromSettings(hWnd);

    if (loadResult.stamp.has_value())
    {
        SettingsHotReload::MarkAppliedStamp(loadResult.stamp.value());
    }

    SettingsHotReload::NotifyParticipants();
    return 0;
}

namespace
{
LRESULT OnMainWindowCreate(HWND hWnd, [[maybe_unused]] const CREATESTRUCTW* createStruct)
{
    Debug::Perf::Scope wmCreatePerf(L"App.Startup.MainWindow.WM_CREATE");
    wmCreatePerf.SetDetail(kMainWindowId);
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: begin");
    }
#endif

    if (WTSRegisterSessionNotification(hWnd, NOTIFY_FOR_THIS_SESSION) == FALSE)
    {
        Debug::Warning(L"Failed to register the main window for session-boundary notifications (error={}).", GetLastError());
    }

    g_menuBarVisible     = true;
    g_functionBarVisible = true;
    if (g_settings.mainMenu.has_value())
    {
        g_menuBarVisible     = g_settings.mainMenu.value().menuBarVisible;
        g_functionBarVisible = g_settings.mainMenu.value().functionBarVisible;
    }
    g_menuBarTemporarilyShown = false;

    {
        Debug::Perf::Scope perf(L"App.Startup.MainWindow.Menus");
        perf.SetDetail(kMainWindowId);
        static_cast<void>(ReloadLocalizedMainMenu(hWnd, false));
    }

    if (g_mainMenuHandle)
    {
        SetMenu(hWnd, nullptr);
        DrawMenuBar(hWnd);
    }

    const AppTheme initialTheme = ResolveConfiguredTheme();
    GetMainMenuBarHost().SetTheme(initialTheme);
    if (! GetMainMenuBarHost().EnsureCreated(hWnd))
    {
        const std::wstring caption = LoadStringResource(nullptr, IDS_CAPTION_ERROR);
        const std::wstring message = L"Failed to create the DxUI main menu bar surface.";
        ShowFatalErrorDialog(hWnd, caption.c_str(), message.c_str());
        wmCreatePerf.SetHr(E_FAIL);
        return -1;
    }
    GetMainMenuBarHost().SyncMenuModel();

    {
        Debug::Perf::Scope perf(L"App.Startup.FolderWindow.Create");
        perf.SetDetail(kMainWindowId);
        const HWND folderWindow = GetFolderWindow().Create(hWnd, 0, 0, 0, 0);
        g_hFolderWindow.store(folderWindow, std::memory_order_release);
        perf.SetHr(folderWindow ? S_OK : E_FAIL);
    }
    if (! g_hFolderWindow.load(std::memory_order_acquire))
    {
        const std::wstring caption = LoadStringResource(nullptr, IDS_CAPTION_ERROR);
        const std::wstring message = LoadStringResource(nullptr, IDS_MSG_FAILED_CREATE_FOLDERWINDOW);
        ShowFatalErrorDialog(hWnd, caption.c_str(), message.c_str());
        wmCreatePerf.SetHr(E_FAIL);
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: folder window create failed");
        }
#endif
        return -1;
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: folder window created");
    }
#endif

    GetFolderWindow().SetSettings(&g_settings);
    // Only the running application's owner publishes the process-wide transfer limit.
    GetFolderWindow().ApplyFileOperationSettings();
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: folder settings pointer set");
    }
#endif
    GetFolderWindow().SetShortcutManager(&g_shortcutManager);
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: shortcut manager set");
    }
#endif
    GetFolderWindow().SetFunctionBarVisible(g_functionBarVisible);
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: function bar visibility set");
    }
#endif

    AdjustLayout(hWnd);
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: layout adjusted");
    }
#endif

    GetFolderWindow().SetShowSortMenuCallback([hWnd](FolderWindow::Pane pane, POINT screenPoint) { ShowSortMenuPopup(hWnd, pane, screenPoint); });

    {
        Debug::Perf::Scope perf(L"App.Startup.ApplyAppTheme");
        perf.SetDetail(kMainWindowId);
        ApplyAppTheme(hWnd);
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: theme applied");
    }
#endif

    const std::filesystem::path safeDefault = GetDefaultFolder().value_or(std::filesystem::path(L"C:\\"));

    const Common::Settings::FolderPane* leftSettings  = nullptr;
    const Common::Settings::FolderPane* rightSettings = nullptr;
    FolderWindow::Pane activePane                     = FolderWindow::Pane::Left;
    float splitRatio                                  = 0.5f;
    std::optional<FolderWindow::Pane> zoomedPane;
    std::optional<float> zoomRestoreSplitRatio;
    uint32_t folderHistoryMax = 20u;
    bool showHiddenFiles      = true;
    bool showSystemFiles      = true;
    std::vector<std::filesystem::path> folderHistory;

#ifdef ENABLE_TESTS
    const bool useDeterministicSelfTestPaneStartup = IsRunningAnySelfTest();
#else
    const bool useDeterministicSelfTestPaneStartup = false;
#endif

    if (! useDeterministicSelfTestPaneStartup && g_settings.folders)
    {
        const auto& folders = *g_settings.folders;
        splitRatio          = folders.layout.splitRatio;
        if (folders.active == kRightPaneSlot)
        {
            activePane = FolderWindow::Pane::Right;
        }

        if (folders.layout.zoomedPane.has_value())
        {
            if (folders.layout.zoomedPane.value() == kLeftPaneSlot)
            {
                zoomedPane = FolderWindow::Pane::Left;
            }
            else if (folders.layout.zoomedPane.value() == kRightPaneSlot)
            {
                zoomedPane = FolderWindow::Pane::Right;
            }
        }
        if (folders.layout.zoomRestoreSplitRatio.has_value())
        {
            zoomRestoreSplitRatio = folders.layout.zoomRestoreSplitRatio.value();
        }

        folderHistoryMax = folders.historyMax;
        showHiddenFiles  = folders.showHiddenFiles;
        showSystemFiles  = folders.showSystemFiles;
        folderHistory    = folders.history;

        for (const auto& item : folders.items)
        {
            if (item.slot == kLeftPaneSlot)
            {
                leftSettings = &item;
            }
            else if (item.slot == kRightPaneSlot)
            {
                rightSettings = &item;
            }
        }
    }

    GetFolderWindow().SetSplitRatio(splitRatio);
    GetFolderWindow().SetActivePane(activePane);
    GetFolderWindow().SetZoomState(zoomedPane, zoomRestoreSplitRatio);
    GetFolderWindow().SetFolderHistoryMax(folderHistoryMax);
    GetFolderWindow().SetShowHiddenFiles(showHiddenFiles);
    GetFolderWindow().SetShowSystemFiles(showSystemFiles);
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: base folder settings applied");
    }
#endif

    auto applyPane = [&](FolderWindow::Pane pane, const Common::Settings::FolderPane* settingsPane)
    {
        Debug::Perf::Scope perf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left" : L"App.Startup.ApplyPane.Right");

        std::filesystem::path current = safeDefault;

        if (! useDeterministicSelfTestPaneStartup && settingsPane && ! settingsPane->current.empty())
        {
            current = settingsPane->current;
        }

        FolderView::DisplayMode displayMode     = FolderView::DisplayMode::Brief;
        FolderView::SortBy sortBy               = FolderView::SortBy::Name;
        FolderView::SortDirection sortDirection = FolderView::SortDirection::Ascending;
        bool fileExtensionsVisible              = true;
        bool navigationBarVisible               = true;
        bool filterBarVisible                   = false;
        bool statusBarVisible                   = true;
        uint32_t thumbnailSizeDip               = Common::Settings::Thumbnail::kDefaultSizeDip;
        if (! useDeterministicSelfTestPaneStartup && settingsPane)
        {
            displayMode           = DisplayModeFromSettings(settingsPane->view.display);
            sortBy                = SortByFromSettings(settingsPane->view.sortBy);
            sortDirection         = SortDirectionFromSettings(settingsPane->view.sortDirection);
            fileExtensionsVisible = settingsPane->view.fileExtensionsVisible;
            thumbnailSizeDip      = settingsPane->view.thumbnailSizeDip;
            if (settingsPane->view.thumbnailsVisible)
            {
                displayMode = FolderView::DisplayMode::Thumbnails;
            }
            navigationBarVisible = settingsPane->view.navigationBarVisible;
            filterBarVisible     = settingsPane->view.filterBarVisible;
            statusBarVisible     = settingsPane->view.statusBarVisible;
        }

        perf.SetDetail(current.native());
        perf.SetValue0(static_cast<uint64_t>(displayMode));
        perf.SetValue1(static_cast<uint64_t>(sortBy));

        {
            Debug::Perf::Scope callPerf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left.SetFileExtensionsVisible"
                                                                         : L"App.Startup.ApplyPane.Right.SetFileExtensionsVisible");
            callPerf.SetDetail(current.native());
            callPerf.SetValue0(fileExtensionsVisible ? 1u : 0u);
            GetFolderWindow().SetFileExtensionsVisible(pane, fileExtensionsVisible);
        }
        {
            Debug::Perf::Scope callPerf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left.SetNavigationBarVisible"
                                                                         : L"App.Startup.ApplyPane.Right.SetNavigationBarVisible");
            callPerf.SetDetail(current.native());
            callPerf.SetValue0(navigationBarVisible ? 1u : 0u);
            GetFolderWindow().SetNavigationBarVisible(pane, navigationBarVisible);
        }
        {
            Debug::Perf::Scope callPerf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left.SetFilterBarVisible"
                                                                         : L"App.Startup.ApplyPane.Right.SetFilterBarVisible");
            callPerf.SetDetail(current.native());
            callPerf.SetValue0(filterBarVisible ? 1u : 0u);
            GetFolderWindow().SetFilterBarVisible(pane, filterBarVisible);
        }
        {
            Debug::Perf::Scope callPerf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left.SetStatusBarVisible"
                                                                         : L"App.Startup.ApplyPane.Right.SetStatusBarVisible");
            callPerf.SetDetail(current.native());
            callPerf.SetValue0(statusBarVisible ? 1u : 0u);
            GetFolderWindow().SetStatusBarVisible(pane, statusBarVisible);
        }
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(pane == FolderWindow::Pane::Left ? L"OnMainWindowCreate: left status bar set"
                                                                           : L"OnMainWindowCreate: right status bar set");
        }
#endif
        {
            Debug::Perf::Scope callPerf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left.SetSort" : L"App.Startup.ApplyPane.Right.SetSort");
            callPerf.SetDetail(current.native());
            callPerf.SetValue0(static_cast<uint64_t>(sortBy));
            callPerf.SetValue1(static_cast<uint64_t>(sortDirection));
            GetFolderWindow().SetSort(pane, sortBy, sortDirection);
        }
        {
            Debug::Perf::Scope callPerf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left.SetThumbnailSize"
                                                                         : L"App.Startup.ApplyPane.Right.SetThumbnailSize");
            callPerf.SetDetail(current.native());
            callPerf.SetValue0(thumbnailSizeDip);
            GetFolderWindow().SetThumbnailSizeDip(pane, thumbnailSizeDip);
        }
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(pane == FolderWindow::Pane::Left ? L"OnMainWindowCreate: left sort set" : L"OnMainWindowCreate: right sort set");
        }
#endif
        {
            Debug::Perf::Scope callPerf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left.SetDisplayMode"
                                                                         : L"App.Startup.ApplyPane.Right.SetDisplayMode");
            callPerf.SetDetail(current.native());
            callPerf.SetValue0(static_cast<uint64_t>(displayMode));
            GetFolderWindow().SetDisplayMode(pane, displayMode);
        }
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            SelfTest::AppendSelfTestTrace(pane == FolderWindow::Pane::Left ? L"OnMainWindowCreate: left display mode set"
                                                                           : L"OnMainWindowCreate: right display mode set");
        }
#endif
        {
            Debug::Perf::Scope callPerf(pane == FolderWindow::Pane::Left ? L"App.Startup.ApplyPane.Left.SetFolderPath"
                                                                         : L"App.Startup.ApplyPane.Right.SetFolderPath");
            callPerf.SetDetail(current.native());
            if (! useDeterministicSelfTestPaneStartup)
            {
                GetFolderWindow().SetFolderPath(pane, current);
            }
        }
#ifdef ENABLE_TESTS
        if (IsRunningAnySelfTest())
        {
            if (useDeterministicSelfTestPaneStartup)
            {
                SelfTest::AppendSelfTestTrace(pane == FolderWindow::Pane::Left ? L"OnMainWindowCreate: left folder path skipped for selftest"
                                                                               : L"OnMainWindowCreate: right folder path skipped for selftest");
            }
            else
            {
                SelfTest::AppendSelfTestTrace(pane == FolderWindow::Pane::Left ? L"OnMainWindowCreate: left folder path set"
                                                                               : L"OnMainWindowCreate: right folder path set");
            }
        }
#endif
    };

    applyPane(FolderWindow::Pane::Left, leftSettings);
    applyPane(FolderWindow::Pane::Right, rightSettings);
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: pane settings applied");
    }
#endif

    if (! useDeterministicSelfTestPaneStartup && ! folderHistory.empty())
    {
        Debug::Perf::Scope perf(L"App.Startup.FolderHistory.Set");
        perf.SetDetail(kMainWindowId);
        perf.SetValue0(folderHistory.size());
        GetFolderWindow().SetFolderHistory(folderHistory);
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: folder history processed");
    }
#endif

    const HRESULT hotReloadHr = useDeterministicSelfTestPaneStartup ? S_FALSE : SettingsHotReload::Start(hWnd, kAppId);
    if (FAILED(hotReloadHr))
    {
        Debug::Warning(L"SettingsHotReload::Start failed (hr=0x{:08X})", static_cast<unsigned long>(hotReloadHr));
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(std::format(L"OnMainWindowCreate: hot reload start hr=0x{:08X}", static_cast<unsigned>(hotReloadHr)));
    }
#endif

#ifdef ENABLE_TESTS
    if (g_runCompareDirectoriesSelfTest)
    {
        SplashScreen::IfExistSetText(L"Launching compare-selftest...");
        SelfTest::SelfTestSuiteResult compareResult;
        Debug::Info(L"CompareSelfTest: running");
        SelfTest::InitSelfTestRun(g_selfTestOptions);
        SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, L"CompareSelfTest: begin");
        SelfTest::AppendSelfTestTrace(L"CompareSelfTest: begin");
        g_selfTestExitCode |= RunCompareDirectoriesSelfTestPlan(g_selfTestOptions, &compareResult) ? 0 : 1;
        RecordSelfTestSuite(compareResult);
        if (g_selfTestExitCode != 0)
        {
            SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, L"CompareSelfTest: FAIL");
            SelfTest::AppendSelfTestTrace(L"CompareSelfTest: FAIL");
            if (! compareResult.failureMessage.empty())
            {
                SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, compareResult.failureMessage);
                SelfTest::AppendSelfTestTrace(compareResult.failureMessage);
            }
        }
        else
        {
            SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, L"CompareSelfTest: PASS");
            SelfTest::AppendSelfTestTrace(L"CompareSelfTest: PASS");
        }
        TraceSelfTestExitCode(L"CompareSelfTest: end", g_selfTestExitCode);
    }

    const bool deferCommandsSelfTest = g_runCommandsSelfTest && ! g_runCompareDirectoriesSelfTest && ! g_runFileOpsSelfTest;

    if (g_runCommandsSelfTest && ! deferCommandsSelfTest)
    {
        static_cast<void>(RunCommandsSelfTestAndRequestShutdown(hWnd));
    }
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: command selftest dispatch processed");
    }
#endif

    if (g_runFileOpsSelfTest)
    {
        SplashScreen::IfExistSetText(L"Launching file-operations self-test...");
        Debug::Info(L"FileOpsSelfTest: scheduling");
        SelfTest::InitSelfTestRun(g_selfTestOptions);
        SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::FileOperations, L"FileOpsSelfTest: scheduling");
        const std::vector<std::wstring> baseFileOpsRunFilters    = FileOperationsSelfTest::BuildRunFilters(g_selfTestOptions);
        const std::vector<std::wstring> baseFileOpsExpectedCases = FileOperationsSelfTest::BuildExpectedCaseNames(g_selfTestOptions);
        FileOpsExecutionPlan fileOpsExecutionPlan = BuildFileOpsExecutionPlan(baseFileOpsRunFilters, baseFileOpsExpectedCases, g_selfTestOptions);
        g_fileOpsSelfTestRunFilters               = std::move(fileOpsExecutionPlan.filters);
        g_fileOpsSelfTestRunRepeatIndexes         = std::move(fileOpsExecutionPlan.repeatIndexes);
        g_fileOpsSelfTestExpectedCases            = std::move(fileOpsExecutionPlan.expectedCases);
        g_fileOpsSelfTestRunIndex                 = 0;
        g_fileOpsSelfTestAggregateResult          = {};
        g_fileOpsSelfTestAggregateResult.suite    = SelfTest::SelfTestSuite::FileOperations;

        if (g_fileOpsSelfTestRunFilters.empty() || g_fileOpsSelfTestExpectedCases.empty())
        {
            const std::wstring message = std::format(L"FileOpsSelfTest: unknown case/family filter '{}'.", g_selfTestOptions.caseFilter);
            Debug::Error(L"{}", message);
            SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::FileOperations, message);
            SelfTest::AppendSelfTestTrace(message);

            SelfTest::SelfTestSuiteResult failure{};
            failure.suite          = SelfTest::SelfTestSuite::FileOperations;
            failure.failed         = 1;
            failure.failureMessage = message;
            RecordSelfTestSuite(std::move(failure));

            g_selfTestExitCode |= 1;
            TraceSelfTestExitCode(L"FileOpsSelfTest: scheduling failed", g_selfTestExitCode);
            FinalizeSelfTestRun();
            PostQuitMessage(g_selfTestExitCode);
            return 0;
        }

        StartNextFileOpsSelfTestRun(hWnd);
        if (SetTimer(hWnd, kFileOpsSelfTestTimerId, kFileOpsSelfTestTimerIntervalMs, nullptr) == 0)
        {
            const HRESULT hr     = HRESULT_FROM_WIN32(GetLastError());
            std::wstring message = std::format(L"FileOpsSelfTest: SetTimer failed: 0x{:08X}", static_cast<unsigned>(hr));
            Debug::Error(L"{}", message);
            SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::FileOperations, message);
            SelfTest::AppendSelfTestTrace(message);

            SelfTest::SelfTestSuiteResult failure{};
            failure.suite          = SelfTest::SelfTestSuite::FileOperations;
            failure.failed         = 1;
            failure.failureMessage = std::move(message);
            RecordSelfTestSuite(std::move(failure));

            g_selfTestExitCode |= 1;
            TraceSelfTestExitCode(L"FileOpsSelfTest: scheduling failed", g_selfTestExitCode);
            FinalizeSelfTestRun();
            PostQuitMessage(g_selfTestExitCode);
        }
    }

    if (deferCommandsSelfTest)
    {
        SplashScreen::IfExistSetText(L"Scheduling commands-selftest...");
        if (PostMessageW(hWnd, kCommandsSelfTestStartMessage, 0, 0) == 0)
        {
            FinalizeSelfTestRun();
            PostQuitMessage(g_selfTestExitCode);
        }
    }
    else if ((g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest) && ! g_runFileOpsSelfTest)
    {
        // Selftests may exit before the app reaches its normal "input ready" phase.
        // Close the splash and route shutdown through WM_CLOSE/WM_DESTROY so graphics resources are torn down
        // before CRT/static destruction (avoids late D2D/D3D/icon-cache access during process shutdown).
        SplashScreen::CloseIfExist();
        if (PostMessageW(hWnd, WM_CLOSE, 0, 0) == 0)
        {
            PostQuitMessage(g_selfTestExitCode);
        }
    }
#endif

    wmCreatePerf.SetHr(S_OK);
#ifdef ENABLE_TESTS
    if (IsRunningAnySelfTest())
    {
        SelfTest::AppendSelfTestTrace(L"OnMainWindowCreate: success");
    }
#endif
    return 0;
}

void EnterFullScreen(HWND hWnd) noexcept
{
    if (! hWnd || IsWindow(hWnd) == FALSE || g_fullScreenState.active)
    {
        return;
    }

    g_fullScreenState.savedStyle   = static_cast<DWORD>(GetWindowLongPtrW(hWnd, GWL_STYLE));
    g_fullScreenState.savedExStyle = static_cast<DWORD>(GetWindowLongPtrW(hWnd, GWL_EXSTYLE));

    g_fullScreenState.savedPlacement        = {};
    g_fullScreenState.savedPlacement.length = sizeof(WINDOWPLACEMENT);
    if (GetWindowPlacement(hWnd, &g_fullScreenState.savedPlacement) == FALSE)
    {
        // Fallback: synthesize a placement from the current window rectangle.
        RECT windowRect{};
        if (GetWindowRect(hWnd, &windowRect) != FALSE)
        {
            g_fullScreenState.savedPlacement.length           = sizeof(WINDOWPLACEMENT);
            g_fullScreenState.savedPlacement.flags            = 0;
            g_fullScreenState.savedPlacement.showCmd          = SW_SHOWNORMAL;
            g_fullScreenState.savedPlacement.ptMinPosition.x  = windowRect.left;
            g_fullScreenState.savedPlacement.ptMinPosition.y  = windowRect.top;
            g_fullScreenState.savedPlacement.ptMaxPosition.x  = windowRect.left;
            g_fullScreenState.savedPlacement.ptMaxPosition.y  = windowRect.top;
            g_fullScreenState.savedPlacement.rcNormalPosition = windowRect;
        }
        else
        {
            // Indicate that there is no valid placement information.
            g_fullScreenState.savedPlacement.length = 0;
        }
    }

    MONITORINFO mi{};
    mi.cbSize              = sizeof(mi);
    const HMONITOR monitor = MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST);
    if (! monitor || GetMonitorInfoW(monitor, &mi) == FALSE)
    {
        return;
    }

    DWORD newStyle = g_fullScreenState.savedStyle;
    newStyle &= ~WS_OVERLAPPEDWINDOW;
    newStyle |= WS_POPUP;

    DWORD newExStyle = g_fullScreenState.savedExStyle;
    newExStyle |= WS_EX_TOPMOST;

    SetWindowLongPtrW(hWnd, GWL_STYLE, static_cast<LONG_PTR>(newStyle));
    SetWindowLongPtrW(hWnd, GWL_EXSTYLE, static_cast<LONG_PTR>(newExStyle));

    const int x      = mi.rcMonitor.left;
    const int y      = mi.rcMonitor.top;
    const int width  = mi.rcMonitor.right - mi.rcMonitor.left;
    const int height = mi.rcMonitor.bottom - mi.rcMonitor.top;

    SetWindowPos(hWnd, HWND_TOPMOST, x, y, width, height, SWP_FRAMECHANGED | SWP_NOOWNERZORDER | SWP_NOACTIVATE);
    g_fullScreenState.active = true;
}

void ExitFullScreen(HWND hWnd) noexcept
{
    if (! hWnd || IsWindow(hWnd) == FALSE || ! g_fullScreenState.active)
    {
        return;
    }

    SetWindowLongPtrW(hWnd, GWL_STYLE, static_cast<LONG_PTR>(g_fullScreenState.savedStyle));
    SetWindowLongPtrW(hWnd, GWL_EXSTYLE, static_cast<LONG_PTR>(g_fullScreenState.savedExStyle));

    WINDOWPLACEMENT placement = g_fullScreenState.savedPlacement;
    if ((g_fullScreenState.savedStyle & WS_VISIBLE) == 0)
    {
        placement.showCmd = SW_HIDE;
    }

    if (placement.length == sizeof(WINDOWPLACEMENT))
    {
        static_cast<void>(SetWindowPlacement(hWnd, &placement));
    }
    else if ((g_fullScreenState.savedStyle & WS_VISIBLE) == 0)
    {
        ShowWindow(hWnd, SW_HIDE);
    }

    const HWND insertAfter = (g_fullScreenState.savedExStyle & WS_EX_TOPMOST) != 0 ? HWND_TOPMOST : HWND_NOTOPMOST;
    SetWindowPos(hWnd, insertAfter, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_FRAMECHANGED | SWP_NOOWNERZORDER | SWP_NOACTIVATE);

    g_fullScreenState.active = false;
}

void ToggleFullScreen(HWND hWnd) noexcept
{
    if (g_fullScreenState.active)
    {
        ExitFullScreen(hWnd);
    }
    else
    {
        EnterFullScreen(hWnd);
    }
}

void OpenExternalHelp(HWND ownerWindow) noexcept
{
    const HINSTANCE result = ShellExecuteW(ownerWindow, L"open", kExternalHelpUrl, nullptr, nullptr, SW_SHOWNORMAL);
    const auto code        = reinterpret_cast<INT_PTR>(result);
    if (code <= 32)
    {
        Debug::Error(L"External Help: ShellExecuteW failed for '{}' (code={}).", kExternalHelpUrl, static_cast<long long>(code));
    }
}

LRESULT OnMainWindowCommand(HWND hWnd, UINT id, UINT codeNotify, HWND hwndCtl, RedSalamander::Ui::CommandInvocationSource source)
{
    if (g_mainWindowCloseCommitted.load(std::memory_order_acquire))
    {
        return 0;
    }

    const UINT wmId = id;
    switch (wmId)
    {
        case IDM_ABOUT:
        {
            const AppTheme theme = ResolveConfiguredTheme();
            static_cast<void>(ShowAboutDialog(hWnd, theme));
            break;
        }
        case IDM_APP_EXTERNAL_HELP:
        {
            OpenExternalHelp(hWnd);
            break;
        }
        case IDM_FILE_PREFERENCES:
        {
            const AppTheme theme = ResolveConfiguredTheme();
            static_cast<void>(ShowPreferencesDialog(hWnd, kAppId, g_settings, theme));
            break;
        }
        case IDM_APP_SHOW_SHORTCUTS:
        {
            const AppTheme theme = ResolveConfiguredTheme();
            if (g_settings.shortcuts.has_value())
            {
                ShowShortcutsWindow(hWnd, g_settings, g_settings.shortcuts.value(), g_shortcutManager, theme);
            }
            break;
        }
        case IDM_APP_COMMAND_PALETTE: static_cast<void>(ExecuteCommandById(hWnd, L"cmd/app/commandPalette", source)); break;
        case IDM_APP_FULL_SCREEN:
        {
            ToggleFullScreen(hWnd);
            break;
        }
        case IDM_APP_VIEW_WIDTH:
        {
            if (g_hFolderWindow.load(std::memory_order_acquire))
            {
                if (GetFolderWindow().IsViewWidthAdjustActive())
                {
                    GetFolderWindow().CommitViewWidthAdjust();
                }
                else
                {
                    GetFolderWindow().BeginViewWidthAdjust();
                }
            }
            break;
        }
        case IDM_APP_REREAD_ASSOCIATIONS:
        {
            RereadAssociations(hWnd);
            break;
        }
        case IDM_EXIT: SendMessageW(hWnd, WM_CLOSE, 0, 0); break;
        case IDM_VIEW_MENUBAR:
        {
            EnsureMenuHandles(hWnd);

            g_menuBarVisible          = ! g_menuBarVisible;
            g_menuBarTemporarilyShown = false;

            UpdatePaneMenuChecks();
            GetMainMenuBarHost().SyncMenuModel();
            AdjustLayout(hWnd);
            break;
        }
        case IDM_VIEW_FUNCTIONBAR:
        {
            g_functionBarVisible = ! g_functionBarVisible;
            GetFolderWindow().SetFunctionBarVisible(g_functionBarVisible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_VIEW_WINDOW_MENU: SendMessageW(hWnd, WM_SYSCOMMAND, SC_KEYMENU, static_cast<LPARAM>(' ')); break;
        case IDM_VIEW_SWITCH_PANE_FOCUS:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendKeyToFolderView(pane, VK_TAB));
            break;
        }
        case IDM_VIEW_FILEOPS_FAILED_ITEMS:
            GetFolderWindow().CommandToggleFileOperationsIssuesPane();
            UpdatePaneMenuChecks();
            break;
        case IDM_VIEW_FILE_OPERATIONS: GetFolderWindow().CommandShowFileOperations(); break;
        case IDM_APP_COMPARE:
        {
            const auto showErrorAlert = [&](unsigned int messageStringId) noexcept
            {
                const std::wstring title   = LoadStringResource(nullptr, IDS_CAPTION_ERROR);
                const std::wstring message = LoadStringResource(nullptr, messageStringId);

                HostAlertRequest request{};
                request.sizeBytes    = sizeof(request);
                request.scope        = HOST_ALERT_SCOPE_WINDOW;
                request.modality     = HOST_ALERT_MODELESS;
                request.severity     = HOST_ALERT_ERROR;
                request.targetWindow = hWnd;
                request.title        = title.c_str();
                request.message      = message.c_str();
                request.closable     = TRUE;
                static_cast<void>(HostShowAlert(request));
            };
            const auto showInvalidPathAlert = [&](std::wstring_view pathText) noexcept
            {
                const std::wstring title   = LoadStringResource(nullptr, IDS_CAPTION_INVALID_PATH);
                const std::wstring message = FormatStringResource(nullptr, IDS_FMT_INVALID_PATH, pathText);

                HostAlertRequest request{};
                request.sizeBytes    = sizeof(request);
                request.scope        = HOST_ALERT_SCOPE_WINDOW;
                request.modality     = HOST_ALERT_MODELESS;
                request.severity     = HOST_ALERT_ERROR;
                request.targetWindow = hWnd;
                request.title        = title.c_str();
                request.message      = message.c_str();
                request.closable     = TRUE;
                static_cast<void>(HostShowAlert(request));
            };

            const std::wstring_view leftPluginId  = GetFolderWindow().GetFileSystemPluginId(FolderWindow::Pane::Left);
            const std::wstring_view rightPluginId = GetFolderWindow().GetFileSystemPluginId(FolderWindow::Pane::Right);
            if (leftPluginId.empty() || rightPluginId.empty())
            {
                showErrorAlert(IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS);
                break;
            }

            const std::optional<std::filesystem::path> leftRoot  = GetFolderWindow().GetCurrentPluginPath(FolderWindow::Pane::Left);
            const std::optional<std::filesystem::path> rightRoot = GetFolderWindow().GetCurrentPluginPath(FolderWindow::Pane::Right);
            if (! leftRoot.has_value() || ! rightRoot.has_value() || leftRoot->empty() || rightRoot->empty())
            {
                std::wstring_view badPath;
                if (leftRoot.has_value() && ! leftRoot->empty())
                {
                    if (rightRoot.has_value())
                    {
                        badPath = rightRoot->native();
                    }
                }
                else if (leftRoot.has_value())
                {
                    badPath = leftRoot->native();
                }

                showInvalidPathAlert(badPath);
                break;
            }

            const std::optional<std::filesystem::path> leftCurrent  = GetFolderWindow().GetCurrentPath(FolderWindow::Pane::Left);
            const std::optional<std::filesystem::path> rightCurrent = GetFolderWindow().GetCurrentPath(FolderWindow::Pane::Right);

            NavigationLocation::Location leftLocation{};
            NavigationLocation::Location rightLocation{};
            if (! leftCurrent.has_value() || ! rightCurrent.has_value() || ! NavigationLocation::TryParseLocation(leftCurrent->native(), leftLocation) ||
                ! NavigationLocation::TryParseLocation(rightCurrent->native(), rightLocation))
            {
                showInvalidPathAlert({});
                break;
            }

            const auto findPluginById = [](std::wstring_view id) noexcept -> const FileSystemPluginManager::PluginEntry*
            {
                for (const FileSystemPluginManager::PluginEntry& entry : FileSystemPluginManager::GetInstance().GetPlugins())
                {
                    if (CompareStringOrdinal(entry.id.c_str(), -1, id.data(), static_cast<int>(id.size()), TRUE) == CSTR_EQUAL)
                    {
                        return &entry;
                    }
                }

                return nullptr;
            };

            const FileSystemPluginManager::PluginEntry* leftPlugin  = findPluginById(leftPluginId);
            const FileSystemPluginManager::PluginEntry* rightPlugin = findPluginById(rightPluginId);
            if (! leftPlugin || ! rightPlugin || leftPlugin->disabled || rightPlugin->disabled || ! leftPlugin->loadable || ! rightPlugin->loadable)
            {
                showErrorAlert(IDS_MSG_PANE_OP_REQUIRES_COMPATIBLE_FS);
                break;
            }

            CompareDirectoriesPaneContext left{};
            left.pluginId        = std::wstring(leftPluginId);
            left.instanceContext = std::move(leftLocation.instanceContext);
            left.rootPluginPath  = leftRoot.value();

            CompareDirectoriesPaneContext right{};
            right.pluginId        = std::wstring(rightPluginId);
            right.instanceContext = std::move(rightLocation.instanceContext);
            right.rootPluginPath  = rightRoot.value();

            const AppTheme theme = ResolveConfiguredTheme();
            static_cast<void>(ShowCompareDirectoriesWindow(hWnd, GetFolderWindow(), g_settings, theme, &g_shortcutManager, std::move(left), std::move(right)));
            break;
        }
        case IDM_PANE_FIND:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();

            FindFilesPaneContext context{};
            context.fileSystem      = GetFolderWindow().GetFileSystem(pane);
            context.pluginId        = std::wstring(GetFolderWindow().GetFileSystemPluginId(pane));
            context.pluginShortId   = std::wstring(GetFolderWindow().GetFileSystemPluginShortId(pane));
            context.instanceContext = std::wstring(GetFolderWindow().GetFileSystemInstanceContext(pane));
            context.rootPluginPath  = GetFolderWindow().GetCurrentPluginPath(pane).value_or(std::filesystem::path{});

            const AppTheme theme = ResolveConfiguredTheme();
            static_cast<void>(ShowFindFilesWindow(hWnd, GetFolderWindow(), g_settings, theme, std::move(context)));
            break;
        }
        case IDM_PANE_BATCH_RENAME:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandBatchRename(pane);
            break;
        }
        case IDM_APP_SWAP_PANES: GetFolderWindow().SwapPanes(); break;
        case IDM_VIEW_THEME_PREV: SelectAdjacentTheme(hWnd, -1, source); break;
        case IDM_VIEW_THEME_NEXT: SelectAdjacentTheme(hWnd, 1, source); break;
        case IDM_VIEW_THEME_SYSTEM: SelectThemeTarget(hWnd, L"builtin/system", source); break;
        case IDM_VIEW_THEME_LIGHT: SelectThemeTarget(hWnd, L"builtin/light", source); break;
        case IDM_VIEW_THEME_DARK: SelectThemeTarget(hWnd, L"builtin/dark", source); break;
        case IDM_VIEW_THEME_RAINBOW: SelectThemeTarget(hWnd, L"builtin/rainbow", source); break;
        case IDM_VIEW_THEME_HIGH_CONTRAST_APP: SelectThemeTarget(hWnd, L"builtin/highContrast", source); break;
        case IDM_VIEW_PLUGINS_MANAGE:
        {
            const AppTheme theme = ResolveConfiguredTheme();
            static_cast<void>(ShowPreferencesDialogPlugins(hWnd, kAppId, g_settings, theme));
            break;
        }
        case IDM_VIEW_PANE_STATUSBAR_LEFT:
        case IDM_LEFT_STATUSBAR:
        {
            const bool visible = GetFolderWindow().GetStatusBarVisible(FolderWindow::Pane::Left);
            GetFolderWindow().SetStatusBarVisible(FolderWindow::Pane::Left, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_VIEW_PANE_STATUSBAR_RIGHT:
        case IDM_RIGHT_STATUSBAR:
        {
            const bool visible = GetFolderWindow().GetStatusBarVisible(FolderWindow::Pane::Right);
            GetFolderWindow().SetStatusBarVisible(FolderWindow::Pane::Right, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_VIEW_PANE_HIDDEN_FILES:
        case IDM_LEFT_SHOW_HIDDEN_FILES:
        case IDM_RIGHT_SHOW_HIDDEN_FILES:
        {
            const bool visible = GetFolderWindow().GetShowHiddenFiles();
            GetFolderWindow().SetShowHiddenFiles(! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_VIEW_PANE_SYSTEM_FILES:
        case IDM_LEFT_SHOW_SYSTEM_FILES:
        case IDM_RIGHT_SHOW_SYSTEM_FILES:
        {
            const bool visible = GetFolderWindow().GetShowSystemFiles();
            GetFolderWindow().SetShowSystemFiles(! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_VIEW_PANE_FILE_EXTENSIONS:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
            const bool visible            = GetFolderWindow().GetFileExtensionsVisible(pane);
            GetFolderWindow().SetFileExtensionsVisible(pane, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_LEFT_SHOW_FILE_EXTENSIONS:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            const bool visible = GetFolderWindow().GetFileExtensionsVisible(FolderWindow::Pane::Left);
            GetFolderWindow().SetFileExtensionsVisible(FolderWindow::Pane::Left, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_RIGHT_SHOW_FILE_EXTENSIONS:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            const bool visible = GetFolderWindow().GetFileExtensionsVisible(FolderWindow::Pane::Right);
            GetFolderWindow().SetFileExtensionsVisible(FolderWindow::Pane::Right, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_VIEW_PANE_THUMBNAILS:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
            GetFolderWindow().SetDisplayMode(pane, FolderView::DisplayMode::Thumbnails);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_LEFT_DISPLAY_THUMBNAILS:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetDisplayMode(FolderWindow::Pane::Left, FolderView::DisplayMode::Thumbnails);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_RIGHT_DISPLAY_THUMBNAILS:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetDisplayMode(FolderWindow::Pane::Right, FolderView::DisplayMode::Thumbnails);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_VIEW_PANE_PREVIEW_PANE:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
            GetFolderWindow().TogglePreviewPane(pane);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_LEFT_PREVIEW_PANE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().TogglePreviewPane(FolderWindow::Pane::Left);
            UpdatePaneMenuChecks();
            break;
        case IDM_RIGHT_PREVIEW_PANE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().TogglePreviewPane(FolderWindow::Pane::Right);
            UpdatePaneMenuChecks();
            break;
        case IDM_VIEW_PANE_FILTER_BAR:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
            const bool visible            = GetFolderWindow().GetFilterBarVisible(pane);
            GetFolderWindow().SetFilterBarVisible(pane, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_LEFT_FILTER_BAR:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            const bool visible = GetFolderWindow().GetFilterBarVisible(FolderWindow::Pane::Left);
            GetFolderWindow().SetFilterBarVisible(FolderWindow::Pane::Left, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_RIGHT_FILTER_BAR:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            const bool visible = GetFolderWindow().GetFilterBarVisible(FolderWindow::Pane::Right);
            GetFolderWindow().SetFilterBarVisible(FolderWindow::Pane::Right, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_LEFT_CHANGE_DRIVE: GetFolderWindow().CommandOpenDriveMenu(FolderWindow::Pane::Left); break;
        case IDM_RIGHT_CHANGE_DRIVE: GetFolderWindow().CommandOpenDriveMenu(FolderWindow::Pane::Right); break;
        case IDM_LEFT_GO_TO_BACK: GetFolderWindow().CommandHistoryBack(FolderWindow::Pane::Left); break;
        case IDM_LEFT_GO_TO_FORWARD: GetFolderWindow().CommandHistoryForward(FolderWindow::Pane::Left); break;
        case IDM_LEFT_GO_TO_PARENT_DIRECTORY:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            static_cast<void>(SendKeyToFolderView(FolderWindow::Pane::Left, VK_BACK));
            break;
        case IDM_LEFT_GO_TO_ROOT_DIRECTORY: GetFolderWindow().CommandGoRootDirectory(FolderWindow::Pane::Left); break;
        case IDM_LEFT_GO_TO_PATH_FROM_OTHER_PANE: GetFolderWindow().CommandSetPathFromOtherPane(FolderWindow::Pane::Left); break;
        case IDM_LEFT_HOT_PATHS:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            const AppTheme theme = ResolveConfiguredTheme();
#ifdef ENABLE_TESTS
            if (const auto beforePath = GetFolderWindow().GetCurrentPath(FolderWindow::Pane::Left); beforePath.has_value())
            {
                SelfTest::AppendSelfTestTrace(std::format(L"IDM_LEFT_HOT_PATHS before='{}'", beforePath->wstring()));
            }
#endif
            static_cast<void>(ShowPreferencesDialogHotPaths(hWnd, kAppId, g_settings, theme));
            GetFolderWindow().ResyncNavigationShellFromFolderView(FolderWindow::Pane::Left);
#ifdef ENABLE_TESTS
            if (const auto afterPath = GetFolderWindow().GetCurrentPath(FolderWindow::Pane::Left); afterPath.has_value())
            {
                SelfTest::AppendSelfTestTrace(std::format(L"IDM_LEFT_HOT_PATHS after='{}'", afterPath->wstring()));
            }
#endif
            break;
        }
        case IDM_LEFT_ZOOM_PANEL: GetFolderWindow().ToggleZoomPanel(FolderWindow::Pane::Left); break;
        case IDM_LEFT_FILTER: GetFolderWindow().CommandFilter(FolderWindow::Pane::Left); break;
        case IDM_LEFT_REFRESH: GetFolderWindow().CommandRefresh(FolderWindow::Pane::Left); break;
        case IDM_RIGHT_GO_TO_BACK: GetFolderWindow().CommandHistoryBack(FolderWindow::Pane::Right); break;
        case IDM_RIGHT_GO_TO_FORWARD: GetFolderWindow().CommandHistoryForward(FolderWindow::Pane::Right); break;
        case IDM_RIGHT_GO_TO_PARENT_DIRECTORY:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            static_cast<void>(SendKeyToFolderView(FolderWindow::Pane::Right, VK_BACK));
            break;
        case IDM_RIGHT_GO_TO_ROOT_DIRECTORY: GetFolderWindow().CommandGoRootDirectory(FolderWindow::Pane::Right); break;
        case IDM_RIGHT_GO_TO_PATH_FROM_OTHER_PANE: GetFolderWindow().CommandSetPathFromOtherPane(FolderWindow::Pane::Right); break;
        case IDM_RIGHT_HOT_PATHS:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            const AppTheme theme = ResolveConfiguredTheme();
            static_cast<void>(ShowPreferencesDialogHotPaths(hWnd, kAppId, g_settings, theme));
            GetFolderWindow().ResyncNavigationShellFromFolderView(FolderWindow::Pane::Right);
            break;
        }
        case IDM_RIGHT_ZOOM_PANEL: GetFolderWindow().ToggleZoomPanel(FolderWindow::Pane::Right); break;
        case IDM_RIGHT_FILTER: GetFolderWindow().CommandFilter(FolderWindow::Pane::Right); break;
        case IDM_RIGHT_REFRESH: GetFolderWindow().CommandRefresh(FolderWindow::Pane::Right); break;
        case IDM_VIEW_PANE_NAVBAR_LEFT:
        case IDM_LEFT_NAVIGATION_BAR:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            const bool visible = GetFolderWindow().GetNavigationBarVisible(FolderWindow::Pane::Left);
            GetFolderWindow().SetNavigationBarVisible(FolderWindow::Pane::Left, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_VIEW_PANE_NAVBAR_RIGHT:
        case IDM_RIGHT_NAVIGATION_BAR:
        {
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            const bool visible = GetFolderWindow().GetNavigationBarVisible(FolderWindow::Pane::Right);
            GetFolderWindow().SetNavigationBarVisible(FolderWindow::Pane::Right, ! visible);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_PANE_MENU: SendMessageW(hWnd, WM_SYSCOMMAND, SC_KEYMENU, 0); break;
        case IDM_PANE_USER_MENU: ShowUserMenuPopup(hWnd); break;
        case IDM_PANE_EXECUTE_OPEN:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendCommandToFolderView(pane, IDM_FOLDERVIEW_CONTEXT_OPEN));
            break;
        }
        case IDM_PANE_MOVE_TO_RECYCLE_BIN:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendCommandToFolderView(pane, IDM_FOLDERVIEW_CONTEXT_DELETE));
            break;
        }
        case IDM_PANE_CLIPBOARD_CUT:
        {
            if (GetFolderWindow().TryHandleNavigationEditClipboardCommand(id))
            {
                break;
            }
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            if (HWND folderView = GetFolderWindow().GetFolderViewHwnd(pane))
            {
                auto* view = reinterpret_cast<FolderView*>(GetWindowLongPtrW(folderView, GWLP_USERDATA));
                if (view)
                {
                    static_cast<void>(view->CutSelectionToClipboard());
                }
            }
            break;
        }
        case IDM_PANE_CLIPBOARD_COPY:
        {
            if (GetFolderWindow().TryHandleNavigationEditClipboardCommand(id))
            {
                break;
            }
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendCommandToFolderView(pane, IDM_FOLDERVIEW_CONTEXT_COPY));
            break;
        }
        case IDM_PANE_COPY_PATH_AND_FILE_NAME:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandCopyUncPathAndNameAsText(pane);
            break;
        }
        case IDM_PANE_COPY_PATH_AND_NAME_AS_TEXT:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandCopyPathAndNameAsText(pane);
            break;
        }
        case IDM_PANE_COPY_NAME_AS_TEXT:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandCopyNameAsText(pane);
            break;
        }
        case IDM_PANE_COPY_PATH_AS_TEXT:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandCopyPathAsText(pane);
            break;
        }
        case IDM_PANE_SELECTION_SELECT_ALL:
        {
            if (GetFolderWindow().TryHandleNavigationEditClipboardCommand(id))
            {
                break;
            }
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendCommandToFolderView(pane, IDM_FOLDERVIEW_CONTEXT_SELECT_ALL));
            break;
        }
        case IDM_PANE_SELECTION_SELECT_DIALOG:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionSelectDialog(pane);
            break;
        }
        case IDM_PANE_SELECTION_UNSELECT_ALL:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendCommandToFolderView(pane, IDM_FOLDERVIEW_CONTEXT_UNSELECT_ALL));
            break;
        }
        case IDM_PANE_SELECTION_UNSELECT_DIALOG:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionUnselectDialog(pane);
            break;
        }
        case IDM_PANE_SAVE_SELECTION:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionSave(pane);
            break;
        }
        case IDM_PANE_SELECTION_RESTORE:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionRestore(pane);
            break;
        }
        case IDM_PANE_SELECTION_SELECT_SAME_NAME:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionSelectSameName(pane);
            break;
        }
        case IDM_PANE_SELECTION_UNSELECT_SAME_NAME:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionUnselectSameName(pane);
            break;
        }
        case IDM_PANE_SELECTION_INVERT:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionInvert(pane);
            break;
        }
        case IDM_PANE_SELECTION_SELECT_SAME_EXTENSION:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionSelectSameExtension(pane);
            break;
        }
        case IDM_PANE_SELECTION_UNSELECT_SAME_EXTENSION:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionUnselectSameExtension(pane);
            break;
        }
        case IDM_PANE_SELECTION_HIDE_SELECTED_NAMES:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionHideSelectedNames(pane);
            break;
        }
        case IDM_PANE_SELECTION_HIDE_UNSELECTED_NAMES:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionHideUnselectedNames(pane);
            break;
        }
        case IDM_PANE_SELECTION_SHOW_HIDDEN_NAMES:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionShowHiddenNames(pane);
            break;
        }
        case IDM_PANE_SELECTION_GOTO_PREV_SELECTED_NAME:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionGoToPreviousSelectedName(pane);
            break;
        }
        case IDM_PANE_SELECTION_GOTO_NEXT_SELECTED_NAME:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSelectionGoToNextSelectedName(pane);
            break;
        }
        case IDM_PANE_CLIPBOARD_PASTE:
        {
            if (GetFolderWindow().TryHandleNavigationEditClipboardCommand(id))
            {
                break;
            }
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendCommandToFolderView(pane, IDM_FOLDERVIEW_CONTEXT_PASTE));
            break;
        }
        case IDM_PANE_CLIPBOARD_PASTE_SHORTCUT:
        {
#ifdef ENABLE_TESTS
            SelfTest::AppendSelfTestTrace(std::format(L"WM_COMMAND PasteShortcut enter focus=0x{:X} focusedPane={} focusedView=0x{:X}",
                                                      reinterpret_cast<uintptr_t>(GetFocus()),
                                                      static_cast<int>(GetFolderWindow().GetFocusedPane()),
                                                      reinterpret_cast<uintptr_t>(GetFolderWindow().GetFocusedFolderViewHwnd())));
#endif
            if (GetFolderWindow().TryHandleNavigationEditClipboardCommand(id))
            {
#ifdef ENABLE_TESTS
                SelfTest::AppendSelfTestTrace(L"WM_COMMAND PasteShortcut handled by navigation edit");
#endif
                break;
            }
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            if (HWND folderView = GetFolderWindow().GetFolderViewHwnd(pane))
            {
                auto* view = reinterpret_cast<FolderView*>(GetWindowLongPtrW(folderView, GWLP_USERDATA));
#ifdef ENABLE_TESTS
                SelfTest::AppendSelfTestTrace(std::format(L"WM_COMMAND PasteShortcut folderView=0x{:X} view={} pane={}",
                                                          reinterpret_cast<uintptr_t>(folderView),
                                                          view ? 1 : 0,
                                                          static_cast<int>(pane)));
#endif
                if (view)
                {
                    static_cast<void>(view->PasteShortcutFromClipboard());
                }
            }
            break;
        }
        case IDM_PANE_OPEN_PROPERTIES:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendCommandToFolderView(pane, IDM_FOLDERVIEW_CONTEXT_PROPERTIES));
            break;
        }
        case IDM_PANE_OPEN_SECURITY:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandOpenSecurity(pane);
            break;
        }
        case IDM_PANE_GO_TO_SHORTCUT_OR_LINK_TARGET:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandGoToShortcutOrLinkTarget(pane);
            break;
        }
        case IDM_PANE_CHANGE_ATTRIBUTES:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandChangeAttributes(pane);
            break;
        }
        case IDM_PANE_CONTEXT_MENU:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendKeyToFolderView(pane, VK_APPS));
            break;
        }
        case IDM_PANE_CONTEXT_MENU_CURRENT_DIRECTORY:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandContextMenuCurrentDirectory(pane);
            break;
        }
        case IDM_PANE_SELECT_NEXT:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendKeyToFolderView(pane, VK_INSERT));
            break;
        }
        case IDM_PANE_SELECT_CALC_DIR_SIZE_NEXT:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            static_cast<void>(SendKeyToFolderView(pane, VK_SPACE));
            break;
        }
        case IDM_PANE_CHANGE_DIRECTORY:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandChangeDirectory(pane);
            break;
        }
        case IDM_PANE_SHOW_FOLDERS_HISTORY:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandShowFolderHistory(pane);
            break;
        }
        case IDM_PANE_CONNECT:
        {
            std::optional<std::wstring> remoteName;

            const FolderWindow::Pane pane        = GetFolderWindow().GetFocusedPane();
            const std::wstring_view fileSystemId = GetFolderWindow().GetFileSystemPluginId(pane);
            if (fileSystemId == L"builtin/file-system")
            {
                const std::optional<std::filesystem::path> pathOpt = GetFolderWindow().GetCurrentPluginPath(pane);
                if (pathOpt.has_value())
                {
                    const std::wstring pathText = pathOpt.value().wstring();
                    if (LooksLikeUncPath(pathText))
                    {
                        remoteName = pathText;
                    }
                }
            }

            const DWORD drivesBefore = GetLogicalDrives();
            const HRESULT hr         = ShowConnectNetworkDriveDialog(hWnd, remoteName);
            if (FAILED(hr) || hr == HRESULT_FROM_WIN32(ERROR_CANCELLED))
            {
                break;
            }

            if (drivesBefore == 0)
            {
                break;
            }

            DWORD drivesAfter  = 0;
            DWORD newDriveMask = 0;
            for (int attempt = 0; attempt < 10 && newDriveMask == 0; ++attempt)
            {
                drivesAfter = GetLogicalDrives();
                if (drivesAfter != 0)
                {
                    newDriveMask = drivesAfter & ~drivesBefore;
                }

                if (newDriveMask == 0)
                {
                    Sleep(static_cast<DWORD>(50u));
                }
            }

            if (newDriveMask == 0)
            {
                break;
            }

            std::optional<std::filesystem::path> newDrivePath;
            std::optional<std::filesystem::path> firstNewDrivePath;

            for (unsigned int bitIndex = 0u; bitIndex < 26u; ++bitIndex)
            {
                const DWORD bit = static_cast<DWORD>(1u) << bitIndex;
                if ((newDriveMask & bit) == 0)
                {
                    continue;
                }

                const wchar_t driveLetter = static_cast<wchar_t>(L'A' + bitIndex);
                std::wstring driveRoot;
                driveRoot.push_back(driveLetter);
                driveRoot.append(L":\\");

                const UINT driveType = GetDriveTypeW(driveRoot.c_str());
                if (! firstNewDrivePath.has_value())
                {
                    firstNewDrivePath = std::filesystem::path(driveRoot);
                }
                if (driveType == DRIVE_REMOTE)
                {
                    newDrivePath = std::filesystem::path(driveRoot);
                    break;
                }
            }

            if (! newDrivePath.has_value() && firstNewDrivePath.has_value())
            {
                newDrivePath = firstNewDrivePath.value();
            }

            if (newDrivePath.has_value())
            {
                GetFolderWindow().SetActivePane(pane);
                GetFolderWindow().SetFolderPath(pane, newDrivePath.value());
            }
            break;
        }
        case IDM_PANE_DISCONNECT:
        {
            const DWORD drivesBefore = GetLogicalDrives();

            std::optional<unsigned int> focusedDriveBitIndex;
            std::optional<std::wstring> localName;
            std::optional<std::wstring> remoteName;

            const FolderWindow::Pane pane        = GetFolderWindow().GetFocusedPane();
            const std::wstring_view fileSystemId = GetFolderWindow().GetFileSystemPluginId(pane);
            if (fileSystemId == L"builtin/file-system")
            {
                const std::optional<std::filesystem::path> pathOpt = GetFolderWindow().GetCurrentPluginPath(pane);
                if (pathOpt.has_value())
                {
                    std::wstring pathText = pathOpt.value().wstring();
                    std::replace(pathText.begin(), pathText.end(), L'/', L'\\');

                    if (pathText.size() >= 2 && std::iswalpha(static_cast<wint_t>(pathText[0])) != 0 && pathText[1] == L':')
                    {
                        const wchar_t driveLetter = static_cast<wchar_t>(std::towupper(static_cast<wint_t>(pathText[0])));
                        if (driveLetter >= L'A' && driveLetter <= L'Z')
                        {
                            focusedDriveBitIndex = static_cast<unsigned int>(driveLetter - L'A');
                        }

                        std::wstring driveRoot;
                        driveRoot.push_back(driveLetter);
                        driveRoot.append(L":\\");

                        const UINT driveType = GetDriveTypeW(driveRoot.c_str());
                        if (driveType == DRIVE_REMOTE)
                        {
                            std::wstring local;
                            local.push_back(driveLetter);
                            local.push_back(L':');
                            localName = std::move(local);
                        }
                    }
                    else if (LooksLikeUncPath(pathText))
                    {
                        remoteName = TryGetUncShareRoot(pathText);
                    }
                }
            }

            GetFolderWindow().PrepareForNetworkDriveDisconnect(pane);

            const HRESULT hr = ShowDisconnectNetworkDriveDialog(hWnd, localName, remoteName);
            if (FAILED(hr) || hr == HRESULT_FROM_WIN32(ERROR_CANCELLED))
            {
                break;
            }

            if (drivesBefore == 0 || ! focusedDriveBitIndex.has_value())
            {
                break;
            }

            DWORD drivesAfter      = 0;
            DWORD removedDriveMask = 0;
            for (int attempt = 0; attempt < 10 && removedDriveMask == 0; ++attempt)
            {
                drivesAfter = GetLogicalDrives();
                if (drivesAfter != 0)
                {
                    removedDriveMask = drivesBefore & ~drivesAfter;
                }

                if (removedDriveMask == 0)
                {
                    Sleep(static_cast<DWORD>(50u));
                }
            }

            if (removedDriveMask == 0)
            {
                break;
            }

            const unsigned int bitIndex = focusedDriveBitIndex.value();
            if (bitIndex >= 26u)
            {
                break;
            }

            const DWORD focusedDriveBit = static_cast<DWORD>(1u) << bitIndex;
            if ((removedDriveMask & focusedDriveBit) == 0)
            {
                break;
            }

            GetFolderWindow().SetActivePane(pane);
            GetFolderWindow().SetFolderPath(pane, GetDefaultFileSystemRoot());
            break;
        }
        case IDM_PANE_CONNECTION_MANAGER:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetActivePane();
            const AppTheme theme          = ResolveConfiguredTheme();

            static_cast<void>(ShowConnectionManagerWindow(hWnd, GetFolderWindow(), kAppId, g_settings, theme, {}, static_cast<uint8_t>(pane)));
            break;
        }
        case IDM_PANE_MAKE_FILE_LIST:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandMakeFileList(pane);
            break;
        }
        case IDM_PANE_PACK:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandPack(pane);
            break;
        }
        case IDM_PANE_UNPACK:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandUnpack(pane);
            break;
        }
        case IDM_PANE_LIST_OPENED_FILES:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandListOpenedFiles(pane);
            break;
        }
        case IDM_PANE_CLEANUP_LEFTOVERS:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandCleanUpLeftovers(pane);
            break;
        }
        case IDM_PANE_SHARES:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandSharedDirectories(pane);
            break;
        }
        case IDM_PANE_CHANGE_CASE:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandChangeCase(pane);
            break;
        }
        case IDM_PANE_OPEN_COMMAND_SHELL:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandOpenCommandShell(pane);
            break;
        }
        case IDM_LEFT_TERMINAL_PANE: GetFolderWindow().CommandOpenCommandShell(FolderWindow::Pane::Left); break;
        case IDM_RIGHT_TERMINAL_PANE: GetFolderWindow().CommandOpenCommandShell(FolderWindow::Pane::Right); break;
        case IDM_TERMINAL_OPEN_FLOATING_WINDOW: static_cast<void>(ExecuteCommandById(hWnd, L"cmd/terminal/openFloatingWindow", source)); break;
        case IDM_PANE_QUICK_SEARCH:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandQuickSearch(pane);
            break;
        }
        case IDM_PANE_BRING_CURRENT_DIR_TO_COMMAND_LINE:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandBringCurrentDirToCommandLine(pane);
            break;
        }
        case IDM_PANE_BRING_FILENAME_TO_COMMAND_LINE:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().CommandBringFilenameToCommandLine(pane);
            break;
        }
        case IDM_PANE_BRING_FULL_PATH_TO_TERMINAL: static_cast<void>(ExecuteCommandById(hWnd, L"cmd/pane/bringFullPathToTerminal", source)); break;
        case IDM_PANE_OPEN_CURRENT_FOLDER:
        {
            const FolderWindow::Pane pane                   = GetFolderWindow().GetFocusedPane();
            const std::optional<std::filesystem::path> path = GetFolderWindow().GetCurrentPath(pane);
            if (! path.has_value() || path.value().empty())
            {
                break;
            }

            const std::wstring pathText = path.value().wstring();
            ShellExecuteW(hWnd, L"open", pathText.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
            break;
        }
        case IDM_APP_OPEN_FILE_EXPLORER_DESKTOP:
        case IDM_APP_OPEN_FILE_EXPLORER_DOCUMENTS:
        case IDM_APP_OPEN_FILE_EXPLORER_DOWNLOADS:
        case IDM_APP_OPEN_FILE_EXPLORER_PICTURES:
        case IDM_APP_OPEN_FILE_EXPLORER_MUSIC:
        case IDM_APP_OPEN_FILE_EXPLORER_VIDEOS:
        case IDM_APP_OPEN_FILE_EXPLORER_ONEDRIVE:
        {
            const GUID* folderId = nullptr;
            switch (wmId)
            {
                case IDM_APP_OPEN_FILE_EXPLORER_DESKTOP: folderId = &FOLDERID_Desktop; break;
                case IDM_APP_OPEN_FILE_EXPLORER_DOCUMENTS: folderId = &FOLDERID_Documents; break;
                case IDM_APP_OPEN_FILE_EXPLORER_DOWNLOADS: folderId = &FOLDERID_Downloads; break;
                case IDM_APP_OPEN_FILE_EXPLORER_PICTURES: folderId = &FOLDERID_Pictures; break;
                case IDM_APP_OPEN_FILE_EXPLORER_MUSIC: folderId = &FOLDERID_Music; break;
                case IDM_APP_OPEN_FILE_EXPLORER_VIDEOS: folderId = &FOLDERID_Videos; break;
                case IDM_APP_OPEN_FILE_EXPLORER_ONEDRIVE: folderId = &kKnownFolderIdOneDrive; break;
            }

            if (! folderId)
            {
                break;
            }

            wil::unique_cotaskmem_string folderPath;
            if (SUCCEEDED(SHGetKnownFolderPath(*folderId, 0, nullptr, folderPath.put())) && folderPath)
            {
                ShellExecuteW(hWnd, L"open", folderPath.get(), nullptr, nullptr, SW_SHOWNORMAL);
            }
            break;
        }
        case IDM_PANE_RENAME:
        case IDM_PANE_VIEW:
        case IDM_PANE_ALTERNATE_VIEW:
        case IDM_PANE_EDIT:
        case IDM_PANE_ALTERNATE_EDIT:
        case IDM_PANE_EDIT_NEW:
        case IDM_PANE_VIEW_SPACE:
        case IDM_PANE_COPY_TO_OTHER:
        case IDM_PANE_COPY_TO_OTHER_WITH_OPTIONS:
        case IDM_PANE_MOVE_TO_OTHER:
        case IDM_PANE_MOVE_TO_OTHER_WITH_OPTIONS:
        case IDM_PANE_CREATE_DIR:
        case IDM_PANE_DELETE:
        case IDM_PANE_PERMANENT_DELETE:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);

            switch (wmId)
            {
                case IDM_PANE_RENAME: GetFolderWindow().CommandRename(pane); break;
                case IDM_PANE_VIEW: GetFolderWindow().CommandView(pane); break;
                case IDM_PANE_ALTERNATE_VIEW: GetFolderWindow().CommandAlternateView(pane); break;
                case IDM_PANE_EDIT: GetFolderWindow().CommandEdit(pane); break;
                case IDM_PANE_ALTERNATE_EDIT: GetFolderWindow().CommandAlternateEdit(pane); break;
                case IDM_PANE_EDIT_NEW: GetFolderWindow().CommandEditNew(pane); break;
                case IDM_PANE_VIEW_SPACE: GetFolderWindow().CommandViewSpace(pane); break;
                case IDM_PANE_COPY_TO_OTHER: GetFolderWindow().CommandCopyToOtherPane(pane); break;
                case IDM_PANE_COPY_TO_OTHER_WITH_OPTIONS: GetFolderWindow().CommandCopyToOtherPane(pane, true); break;
                case IDM_PANE_MOVE_TO_OTHER: GetFolderWindow().CommandMoveToOtherPane(pane); break;
                case IDM_PANE_MOVE_TO_OTHER_WITH_OPTIONS: GetFolderWindow().CommandMoveToOtherPane(pane, true); break;
                case IDM_PANE_CREATE_DIR: GetFolderWindow().CommandCreateDirectory(pane); break;
                case IDM_PANE_DELETE: GetFolderWindow().CommandDelete(pane); break;
                case IDM_PANE_PERMANENT_DELETE: GetFolderWindow().CommandPermanentDelete(pane); break;
            }
            break;
        }
        case IDM_PANE_SORT_NAME:
        case IDM_PANE_SORT_EXTENSION:
        case IDM_PANE_SORT_TIME:
        case IDM_PANE_SORT_SIZE:
        case IDM_PANE_SORT_ATTRIBUTES:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);

            FolderView::SortBy sortBy = FolderView::SortBy::Name;
            switch (wmId)
            {
                case IDM_PANE_SORT_NAME: sortBy = FolderView::SortBy::Name; break;
                case IDM_PANE_SORT_EXTENSION: sortBy = FolderView::SortBy::Extension; break;
                case IDM_PANE_SORT_TIME: sortBy = FolderView::SortBy::Time; break;
                case IDM_PANE_SORT_SIZE: sortBy = FolderView::SortBy::Size; break;
                case IDM_PANE_SORT_ATTRIBUTES: sortBy = FolderView::SortBy::Attributes; break;
            }

            GetFolderWindow().CycleSortBy(pane, sortBy);
            break;
        }
        case IDM_PANE_SORT_NONE:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);
            GetFolderWindow().SetSort(pane, FolderView::SortBy::None, FolderView::SortDirection::Ascending);
            break;
        }
        case IDM_PANE_DISPLAY_BRIEF:
        case IDM_PANE_DISPLAY_DETAILED:
        case IDM_PANE_DISPLAY_EXTRA_DETAILED:
        {
            const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
            GetFolderWindow().SetActivePane(pane);

            FolderView::DisplayMode mode = FolderView::DisplayMode::Brief;
            switch (wmId)
            {
                case IDM_PANE_DISPLAY_BRIEF: mode = FolderView::DisplayMode::Brief; break;
                case IDM_PANE_DISPLAY_DETAILED: mode = FolderView::DisplayMode::Detailed; break;
                case IDM_PANE_DISPLAY_EXTRA_DETAILED: mode = FolderView::DisplayMode::ExtraDetailed; break;
            }
            GetFolderWindow().SetDisplayMode(pane, mode);
            UpdatePaneMenuChecks();
            break;
        }
        case IDM_LEFT_SORT_NAME:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Left, FolderView::SortBy::Name);
            break;
        case IDM_LEFT_SORT_EXTENSION:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Left, FolderView::SortBy::Extension);
            break;
        case IDM_LEFT_SORT_TIME:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Left, FolderView::SortBy::Time);
            break;
        case IDM_LEFT_SORT_SIZE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Left, FolderView::SortBy::Size);
            break;
        case IDM_LEFT_SORT_ATTRIBUTES:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Left, FolderView::SortBy::Attributes);
            break;
        case IDM_LEFT_SORT_NONE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetSort(FolderWindow::Pane::Left, FolderView::SortBy::None, FolderView::SortDirection::Ascending);
            break;
        case IDM_LEFT_DISPLAY_BRIEF:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetDisplayMode(FolderWindow::Pane::Left, FolderView::DisplayMode::Brief);
            UpdatePaneMenuChecks();
            break;
        case IDM_LEFT_DISPLAY_DETAILED:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetDisplayMode(FolderWindow::Pane::Left, FolderView::DisplayMode::Detailed);
            UpdatePaneMenuChecks();
            break;
        case IDM_LEFT_DISPLAY_EXTRA_DETAILED:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetDisplayMode(FolderWindow::Pane::Left, FolderView::DisplayMode::ExtraDetailed);
            UpdatePaneMenuChecks();
            break;
        case IDM_RIGHT_SORT_NAME:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Right, FolderView::SortBy::Name);
            break;
        case IDM_RIGHT_SORT_EXTENSION:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Right, FolderView::SortBy::Extension);
            break;
        case IDM_RIGHT_SORT_TIME:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Right, FolderView::SortBy::Time);
            break;
        case IDM_RIGHT_SORT_SIZE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Right, FolderView::SortBy::Size);
            break;
        case IDM_RIGHT_SORT_ATTRIBUTES:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().CycleSortBy(FolderWindow::Pane::Right, FolderView::SortBy::Attributes);
            break;
        case IDM_RIGHT_SORT_NONE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetSort(FolderWindow::Pane::Right, FolderView::SortBy::None, FolderView::SortDirection::Ascending);
            break;
        case IDM_RIGHT_DISPLAY_BRIEF:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetDisplayMode(FolderWindow::Pane::Right, FolderView::DisplayMode::Brief);
            UpdatePaneMenuChecks();
            break;
        case IDM_RIGHT_DISPLAY_DETAILED:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetDisplayMode(FolderWindow::Pane::Right, FolderView::DisplayMode::Detailed);
            UpdatePaneMenuChecks();
            break;
        case IDM_RIGHT_DISPLAY_EXTRA_DETAILED:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetDisplayMode(FolderWindow::Pane::Right, FolderView::DisplayMode::ExtraDetailed);
            UpdatePaneMenuChecks();
            break;
        case IDM_LEFT_THUMBNAIL_SIZE_SMALL:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetThumbnailSizeDip(FolderWindow::Pane::Left, Common::Settings::Thumbnail::StopsDip[0u]);
            break;
        case IDM_LEFT_THUMBNAIL_SIZE_MEDIUM:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetThumbnailSizeDip(FolderWindow::Pane::Left, Common::Settings::Thumbnail::StopsDip[1u]);
            break;
        case IDM_LEFT_THUMBNAIL_SIZE_LARGE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetThumbnailSizeDip(FolderWindow::Pane::Left, Common::Settings::Thumbnail::StopsDip[2u]);
            break;
        case IDM_LEFT_THUMBNAIL_SIZE_EXTRA_LARGE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().SetThumbnailSizeDip(FolderWindow::Pane::Left, Common::Settings::Thumbnail::StopsDip[3u]);
            break;
        case IDM_RIGHT_THUMBNAIL_SIZE_SMALL:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetThumbnailSizeDip(FolderWindow::Pane::Right, Common::Settings::Thumbnail::StopsDip[0u]);
            break;
        case IDM_RIGHT_THUMBNAIL_SIZE_MEDIUM:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetThumbnailSizeDip(FolderWindow::Pane::Right, Common::Settings::Thumbnail::StopsDip[1u]);
            break;
        case IDM_RIGHT_THUMBNAIL_SIZE_LARGE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetThumbnailSizeDip(FolderWindow::Pane::Right, Common::Settings::Thumbnail::StopsDip[2u]);
            break;
        case IDM_RIGHT_THUMBNAIL_SIZE_EXTRA_LARGE:
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().SetThumbnailSizeDip(FolderWindow::Pane::Right, Common::Settings::Thumbnail::StopsDip[3u]);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_ERROR:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySample(FolderWindow::Pane::Left, FolderView::OverlaySeverity::Error);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_WARNING:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySample(FolderWindow::Pane::Left, FolderView::OverlaySeverity::Warning);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_INFORMATION:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySample(FolderWindow::Pane::Left, FolderView::OverlaySeverity::Information);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_BUSY:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySample(FolderWindow::Pane::Left, FolderView::OverlaySeverity::Busy);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_HIDE:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugHideOverlaySample(FolderWindow::Pane::Left);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_ERROR_NONMODAL:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySampleNonModal(FolderWindow::Pane::Left, FolderView::OverlaySeverity::Error);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_WARNING_NONMODAL:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySampleNonModal(FolderWindow::Pane::Left, FolderView::OverlaySeverity::Warning);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_INFORMATION_NONMODAL:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySampleNonModal(FolderWindow::Pane::Left, FolderView::OverlaySeverity::Information);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_CANCELED:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySampleCanceled(FolderWindow::Pane::Left);
            break;
        case IDM_LEFT_OVERLAY_SAMPLE_BUSY_WITH_CANCEL:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Left);
            GetFolderWindow().DebugShowOverlaySampleBusyWithCancel(FolderWindow::Pane::Left);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_ERROR:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySample(FolderWindow::Pane::Right, FolderView::OverlaySeverity::Error);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_WARNING:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySample(FolderWindow::Pane::Right, FolderView::OverlaySeverity::Warning);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_INFORMATION:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySample(FolderWindow::Pane::Right, FolderView::OverlaySeverity::Information);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_BUSY:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySample(FolderWindow::Pane::Right, FolderView::OverlaySeverity::Busy);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_HIDE:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugHideOverlaySample(FolderWindow::Pane::Right);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_ERROR_NONMODAL:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySampleNonModal(FolderWindow::Pane::Right, FolderView::OverlaySeverity::Error);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_WARNING_NONMODAL:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySampleNonModal(FolderWindow::Pane::Right, FolderView::OverlaySeverity::Warning);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_INFORMATION_NONMODAL:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySampleNonModal(FolderWindow::Pane::Right, FolderView::OverlaySeverity::Information);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_CANCELED:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySampleCanceled(FolderWindow::Pane::Right);
            break;
        case IDM_RIGHT_OVERLAY_SAMPLE_BUSY_WITH_CANCEL:
            if (! IsOverlaySampleEnabled())
            {
                break;
            }
            GetFolderWindow().SetActivePane(FolderWindow::Pane::Right);
            GetFolderWindow().DebugShowOverlaySampleBusyWithCancel(FolderWindow::Pane::Right);
            break;
        default:
        {
            const UINT cmdId  = wmId;
            const auto pathIt = g_navigatePathMenuTargets.find(cmdId);
            if (pathIt != g_navigatePathMenuTargets.end())
            {
                GetFolderWindow().SetActivePane(pathIt->second.pane);
                GetFolderWindow().SetFolderPath(pathIt->second.pane, pathIt->second.path);
                break;
            }

            const auto it = g_customThemeMenuIdToThemeId.find(cmdId);
            if (it != g_customThemeMenuIdToThemeId.end())
            {
                SelectThemeTarget(hWnd, it->second, source);
                break;
            }

            const auto pluginIt = g_pluginMenuIdToPluginId.find(cmdId);
            if (pluginIt != g_pluginMenuIdToPluginId.end())
            {
                FileSystemPluginManager& plugins = FileSystemPluginManager::GetInstance();
                const HRESULT hr                 = plugins.SetActivePlugin(pluginIt->second, g_settings);
                if (SUCCEEDED(hr))
                {
                    const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
                    GetFolderWindow().SetActivePane(pane);
                    static_cast<void>(GetFolderWindow().SetFileSystemPluginForPane(pane, pluginIt->second));
                    UpdatePluginsMenuChecks();

                    const HRESULT saveHr = SettingsHotReload::SaveSettingsAndSchema(kAppId, g_settings);
                    if (FAILED(saveHr))
                    {
                        const std::filesystem::path settingsPath = Common::Settings::GetSettingsPath(kAppId);
                        std::wstring title                       = LoadStringResource(nullptr, IDS_CAPTION_ERROR);
                        std::wstring message =
                            FormatStringResource(nullptr, IDS_FMT_SETTINGS_SAVE_FAILED, settingsPath.wstring(), static_cast<unsigned long>(saveHr));
                        GetFolderWindow().ShowPaneAlertOverlay(
                            pane, FolderView::ErrorOverlayKind::Operation, FolderView::OverlaySeverity::Error, std::move(title), std::move(message), saveHr);
                        DBGOUT_ERROR(L"SaveSettings failed (hr=0x{:08X}) path={}\n", static_cast<unsigned long>(saveHr), settingsPath.wstring());
                    }
                }
                break;
            }

            const auto viewWithIt = g_viewWithMenuIdToActionId.find(cmdId);
            if (viewWithIt != g_viewWithMenuIdToActionId.end())
            {
                const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
                GetFolderWindow().CommandViewWith(pane, viewWithIt->second);
                break;
            }

            const auto editWithIt = g_editWithMenuIdToActionId.find(cmdId);
            if (editWithIt != g_editWithMenuIdToActionId.end())
            {
                const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
                GetFolderWindow().CommandEditWith(pane, editWithIt->second);
                break;
            }

            const auto userMenuIt = g_userMenuIdToActionId.find(cmdId);
            if (userMenuIt != g_userMenuIdToActionId.end())
            {
                const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
                GetFolderWindow().CommandUserMenu(pane, userMenuIt->second);
                break;
            }

            const auto newTemplateIt = g_newTemplateMenuIdToTemplateId.find(cmdId);
            if (newTemplateIt != g_newTemplateMenuIdToTemplateId.end())
            {
                const FolderWindow::Pane pane = GetFolderWindow().GetFocusedPane();
                GetFolderWindow().CommandNewFromShellTemplate(pane, newTemplateIt->second);
                break;
            }

            if (const CommandInfo* info = FindCommandInfoByWmCommandId(cmdId))
            {
                ShowCommandNotImplementedMessage(hWnd, info->id);
                break;
            }

            return DefWindowProcW(hWnd, WM_COMMAND, MAKEWPARAM(static_cast<WORD>(id), static_cast<WORD>(codeNotify)), reinterpret_cast<LPARAM>(hwndCtl));
        }
    }

    return 0;
}

LRESULT OnMainWindowSysCommand(HWND hWnd, WPARAM wParam, LPARAM lParam)
{
    if ((wParam & 0xFFF0u) == SC_KEYMENU && g_mainMenuHandle)
    {
        EnsureMenuHandles(hWnd);
        UpdatePaneMenuChecks();
        if (! g_menuBarVisible)
        {
            g_menuBarTemporarilyShown = true;
        }
        AdjustLayout(hWnd);
        if (lParam != 0)
        {
            if (! GetMainMenuBarHost().ActivateMnemonic(static_cast<wchar_t>(lParam)))
            {
                static_cast<void>(GetMainMenuBarHost().FocusFirstItem());
            }
        }
        else
        {
            static_cast<void>(GetMainMenuBarHost().FocusFirstItem());
        }
        return 0;
    }
    return DefWindowProcW(hWnd, WM_SYSCOMMAND, wParam, lParam);
}

void RestoreMainWindowFolderFocus(HWND hWnd)
{
    if (! IsWindowEnabled(hWnd))
    {
        return;
    }

    const HWND activeWindow = GetActiveWindow();
    if (activeWindow && activeWindow != hWnd)
    {
        return;
    }

    const HWND folderWindow = g_hFolderWindow.load(std::memory_order_acquire);
    if (! folderWindow)
    {
        return;
    }

    const HWND focused = GetFocus();
    if (focused && (focused == folderWindow || IsChild(folderWindow, focused)))
    {
        return;
    }

    SetFocus(folderWindow);
}

LRESULT OnMainWindowExitMenuLoop(HWND hWnd, [[maybe_unused]] BOOL isTrackPopupMenu)
{
    if (g_menuBarTemporarilyShown && ! g_menuBarVisible)
    {
        g_menuBarTemporarilyShown = false;
        AdjustLayout(hWnd);
    }

    if (GetActiveWindow() == hWnd)
    {
        RestoreMainWindowFolderFocus(hWnd);
    }
    return 0;
}

LRESULT OnMainWindowActivate(HWND hWnd, WORD state)
{
    if (state != WA_INACTIVE)
    {
        RestoreMainWindowFolderFocus(hWnd);
    }
    return 0;
}

LRESULT OnMainWindowSetFocus(HWND hWnd)
{
    RestoreMainWindowFolderFocus(hWnd);
    return 0;
}

LRESULT OnMainWindowPaint(HWND hWnd)
{
    StartupMetrics::MarkFirstPaint(kMainWindowId);
    wil::unique_hdc_paint paint_dc = wil::BeginPaint(hWnd);
    return 0;
}

LRESULT OnMainWindowStartupInputReady([[maybe_unused]] HWND hWnd)
{
    StartupMetrics::MarkInputReady(kMainWindowId);
#ifdef ENABLE_TESTS
    if (! IsRunningAnySelfTest())
#endif
    {
        SplashScreen::RequestCloseIfExist();
    }
    return 0;
}

LRESULT OnMainWindowSize(HWND hWnd, [[maybe_unused]] UINT width, [[maybe_unused]] UINT height)
{
    AdjustLayout(hWnd);
    return 0;
}

LRESULT OnMainWindowDpiChanged(HWND hWnd, UINT newDpi, const RECT* prcNew)
{
    GetFolderWindow().OnDpiChanged(static_cast<float>(newDpi));
    if (prcNew != nullptr)
    {
        SetWindowPos(hWnd, nullptr, prcNew->left, prcNew->top, prcNew->right - prcNew->left, prcNew->bottom - prcNew->top, SWP_NOZORDER | SWP_NOACTIVATE);
    }

    AdjustLayout(hWnd);
    return 0;
}

LRESULT OnMainWindowThemeChanged(HWND hWnd)
{
    LocaleFormatting::InvalidateFormatLocaleCache();
    ApplyAppTheme(hWnd);
    return 0;
}

LRESULT OnMainWindowSettingsApplied(HWND hWnd)
{
    ApplyCurrentSettingsToRunningApp(hWnd);
    return 0;
}

LRESULT OnMainWindowPluginsChanged(HWND hWnd)
{
    RefreshRunningPluginsFromSettings(hWnd);
    return 0;
}

LRESULT OnMainWindowConnectionManagerConnect([[maybe_unused]] HWND hWnd, WPARAM wParam, LPARAM lParam)
{
    auto name = TakeMessagePayload<std::wstring>(hWnd, WndMsg::kConnectionManagerConnect, lParam);
    if (! name || name->empty())
    {
        return 0;
    }

#ifdef ENABLE_TESTS
    bool suppressNavigation = false;
    {
        const std::scoped_lock lock(g_debugConnectionManagerConnectMutex);
        g_debugConnectionManagerConnectSeen = true;
        g_debugConnectionManagerConnectPane = static_cast<uint8_t>(wParam == 1u ? 1u : 0u);
        g_debugConnectionManagerConnectName = *name;
        suppressNavigation                  = g_debugConnectionManagerConnectSuppressNavigation;
    }
    if (suppressNavigation)
    {
        return 0;
    }
#endif

    const FolderWindow::Pane pane = (wParam == 1u) ? FolderWindow::Pane::Right : FolderWindow::Pane::Left;
    GetFolderWindow().SetActivePane(pane);

    std::wstring target = L"nav:";
    target.append(*name);
    GetFolderWindow().SetFolderPath(pane, std::filesystem::path(std::move(target)));
    return 0;
}

struct ShutdownCloseWindowSnapshotContext final
{
    DWORD pid        = 0;
    HWND excludeHwnd = nullptr;
    std::vector<HWND> windows;
};

constexpr std::wstring_view kInternalWindowClassPrefix = L"RedSalamander.";
constexpr UINT kShutdownCloseTimeoutMs                 = 1000;
constexpr UINT kFinalizeMainWindowCloseMessage         = WM_APP + 0x47;

BOOL CALLBACK ShutdownCloseEnumWindowsProc(HWND hwnd, LPARAM lParam) noexcept
{
    auto* ctx = reinterpret_cast<ShutdownCloseWindowSnapshotContext*>(lParam);
    if (! ctx || ! hwnd || hwnd == ctx->excludeHwnd)
    {
        return TRUE;
    }

    DWORD windowPid = 0;
    static_cast<void>(GetWindowThreadProcessId(hwnd, &windowPid));
    if (windowPid != ctx->pid)
    {
        return TRUE;
    }

    // Only unowned top-level windows; owned windows will be torn down automatically with their owner.
    if (GetWindow(hwnd, GW_OWNER) != nullptr || GetParent(hwnd) != nullptr)
    {
        return TRUE;
    }

    wchar_t className[256]{};
    const int len = GetClassNameW(hwnd, className, static_cast<int>(std::size(className)));
    if (len <= 0)
    {
        return TRUE;
    }

    if (static_cast<size_t>(len) < kInternalWindowClassPrefix.size())
    {
        return TRUE;
    }

    const std::wstring_view classNameView(className, static_cast<size_t>(len));
    if (! OrdinalString::StartsWithNoCase(classNameView, kInternalWindowClassPrefix))
    {
        return TRUE;
    }

    ctx->windows.push_back(hwnd);
    return TRUE;
}

[[nodiscard]] bool CloseUnownedTopLevelRedSalamanderWindowsForShutdown(HWND excludeHwnd) noexcept
{
    // Our internal window classes follow the "RedSalamander.*" naming convention. Close any unowned top-level windows
    // in this process so they can tear down D2D/D3D resources before DLL/process shutdown.
    ShutdownCloseWindowSnapshotContext ctx{};
    ctx.pid         = GetCurrentProcessId();
    ctx.excludeHwnd = excludeHwnd;
    EnumWindows(&ShutdownCloseEnumWindowsProc, reinterpret_cast<LPARAM>(&ctx));

    bool allClosed = true;
    for (HWND hwnd : ctx.windows)
    {
        if (! hwnd || IsWindow(hwnd) == FALSE)
        {
            continue;
        }

        DWORD_PTR ignoredResult = 0;
        const LRESULT sent      = SendMessageTimeoutW(hwnd, WM_CLOSE, 0, 0, SMTO_ABORTIFHUNG | SMTO_NORMAL, kShutdownCloseTimeoutMs, &ignoredResult);
        if (sent == 0)
        {
            if (IsWindow(hwnd) != FALSE)
            {
                allClosed = false;
            }
            continue;
        }

        if (IsWindow(hwnd) != FALSE)
        {
            allClosed = false;
        }
    }

    return allClosed;
}

LRESULT OnMainWindowClose(HWND hWnd)
{
#ifdef ENABLE_TESTS
    const bool ownedProductionClose =
        g_runFileOpsSelfTest && g_selfTestOptions.caseFilter == OwnedShutdownSelfTest::kCase && OwnedShutdownSelfTest::UsesProductionRoute(hWnd);
    if ((g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest) && ! ownedProductionClose)
    {
        if (! DestroyWindow(hWnd))
        {
            PostQuitMessage(g_selfTestExitCode);
        }
        return 0;
    }
#endif

    if (g_mainWindowCloseCommitted.load(std::memory_order_acquire))
    {
        return 0;
    }

#ifdef ENABLE_TESTS
    if (ownedProductionClose)
    {
        OwnedShutdownSelfTest::RecordCloseAttempt(OwnedShutdownSelfTest::OwnerHasActiveOperations(GetFolderWindow()));
    }
#endif
    if (! GetFolderWindow().ConfirmCancelAllFileOperations(hWnd))
    {
#ifdef ENABLE_TESTS
        if (ownedProductionClose)
        {
            // Reacquire after consent: no FileOperationState borrow across its pump.
            OwnedShutdownSelfTest::RecordDeferredClose(OwnedShutdownSelfTest::OwnerHasActiveOperations(GetFolderWindow()));
        }
#endif
        return 0;
    }
#ifdef ENABLE_TESTS
    if (ownedProductionClose)
    {
        OwnedShutdownSelfTest::RecordAcceptedQuietClose(! OwnedShutdownSelfTest::OwnerHasActiveOperations(GetFolderWindow()));
    }
#endif

    g_mainWindowCloseCommitted.store(true, std::memory_order_release);
    HostBeginPromptShutdown();

    PrepareFloatingTerminalWindowForAppShutdown();

    // Ensure non-owned top-level windows release graphics resources before we tear down the process.
    // The D2D debug layer breaks on shutdown if any D2D objects are still alive at DLL unload time.
    if (! CloseUnownedTopLevelRedSalamanderWindowsForShutdown(hWnd))
    {
        Debug::Warning(L"Shutdown: proceeding while one or more internal top-level windows are still closing.");
    }

    // Post the final destroy so any auxiliary windows that just received WM_CLOSE can process their own
    // posted teardown before the main window posts WM_QUIT.
    if (PostMessageW(hWnd, kFinalizeMainWindowCloseMessage, 0, 0) == FALSE)
    {
        Debug::ErrorWithLastError(L"Shutdown: failed to queue final main-window close.");
        g_mainWindowCloseCommitted.store(false, std::memory_order_release);
        HostResetPromptShutdown();
    }
    return 0;
}

LRESULT OnMainWindowQueryEndSession() noexcept
{
    return TRUE;
}

LRESULT OnMainWindowEndSession(HWND hWnd, bool sessionEnding) noexcept
{
    if (sessionEnding)
    {
        g_mainWindowCloseCommitted.store(true, std::memory_order_release);
        HostBeginPromptShutdown();
        HostClearConnectionSessionState();
        PrepareFloatingTerminalWindowForAppShutdown();
        CaptureAndSaveRuntimeSettingsForSessionEnd(hWnd);
    }
    return 0;
}

LRESULT OnMainWindowSessionChange(WPARAM reason) noexcept
{
    switch (reason)
    {
        case WTS_SESSION_LOCK:
        case WTS_SESSION_LOGOFF:
        case WTS_CONSOLE_DISCONNECT:
        case WTS_REMOTE_DISCONNECT: HostClearConnectionSessionState(); break;
        default: break;
    }
    return 0;
}

LRESULT OnMainWindowDestroy(HWND hWnd)
{
    g_mainWindowCloseCommitted.store(true, std::memory_order_release);
    HostBeginPromptShutdown();
    static_cast<void>(WTSUnRegisterSessionNotification(hWnd));
    HostClearConnectionSessionState();
    SettingsHotReload::StopWatchingForProcessShutdown();
    GetMainMenuBarHost().Destroy();

#ifdef ENABLE_TESTS
    const bool ownedProductionClose =
        g_runFileOpsSelfTest && g_selfTestOptions.caseFilter == OwnedShutdownSelfTest::kCase && OwnedShutdownSelfTest::UsesProductionRoute(hWnd);
    if ((g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest) && ! ownedProductionClose)
    {
        SettingsHotReload::BeginProcessShutdown();
        PrepareFloatingTerminalWindowForAppShutdown();
        if (const HWND floatingTerminal = GetFloatingTerminalWindowHandle())
        {
            SendMessageW(floatingTerminal, WM_CLOSE, 0u, 0);
        }
        GetFolderWindow().CloseAllViewers();
        GetFolderWindow().SetSettings(nullptr);
        if (g_hFolderWindow.exchange(nullptr, std::memory_order_acq_rel))
        {
            GetFolderWindow().Destroy();
        }
        SelfTest::AppendSelfTestTrace(L"OnMainWindowDestroy: folder window destroyed");
        SelfTest::AppendSelfTestTrace(L"OnMainWindowDestroy: file-system plugin shutdown begin");
        FileSystemPluginManager::GetInstance().Shutdown(g_settings);
        SelfTest::AppendSelfTestTrace(L"OnMainWindowDestroy: file-system plugin shutdown complete");
        SelfTest::AppendSelfTestTrace(L"OnMainWindowDestroy: viewer plugin shutdown begin");
        ViewerPluginManager::GetInstance().Shutdown(g_settings);
        SelfTest::AppendSelfTestTrace(L"OnMainWindowDestroy: viewer plugin shutdown complete");
        SessionState::Clear();
        SelfTest::AppendSelfTestTrace(L"OnMainWindowDestroy: session state cleared");
        TraceSelfTestExitCode(L"OnMainWindowDestroy: PostQuitMessage",
                              (g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest) ? g_selfTestExitCode : 0);
        PostQuitMessage((g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest) ? g_selfTestExitCode : 0);
        return 0;
    }
#endif

    SaveAppSettings(hWnd);
#ifdef ENABLE_TESTS
    if (ownedProductionClose && ! OwnedShutdownSelfTest::RecordNormalDestroy(hWnd, DebugGetSessionEndSettingsSnapshotForSelfTest().normalTeardownCallCount))
        g_selfTestExitCode |= 1;
#endif
    SessionState::Clear();

#ifdef ENABLE_TESTS
    TraceSelfTestExitCode(L"OnMainWindowDestroy: PostQuitMessage",
                          (g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest) ? g_selfTestExitCode : 0);
    PostQuitMessage((g_runFileOpsSelfTest || g_runCompareDirectoriesSelfTest || g_runCommandsSelfTest) ? g_selfTestExitCode : 0);
#else
    PostQuitMessage(0);
#endif

    return 0;
}

} // namespace

HWND GetAboutDialogHandle() noexcept
{
    const HWND hwnd = FindWindowW(kAboutDialogWindowClassName, nullptr);
    return hwnd && IsWindow(hwnd) != FALSE ? hwnd : nullptr;
}

HWND GetFatalErrorDialogHandle() noexcept
{
    const HWND hwnd = FindWindowW(kFatalErrorDialogWindowClassName, nullptr);
    return hwnd && IsWindow(hwnd) != FALSE ? hwnd : nullptr;
}

#ifdef ENABLE_TESTS
void DebugResetConnectionManagerConnectNavigation() noexcept
{
    const std::scoped_lock lock(g_debugConnectionManagerConnectMutex);
    g_debugConnectionManagerConnectSeen = false;
    g_debugConnectionManagerConnectPane = 0u;
    g_debugConnectionManagerConnectName.clear();
}

void DebugSetConnectionManagerConnectNavigationSuppressed(bool suppressed) noexcept
{
    const std::scoped_lock lock(g_debugConnectionManagerConnectMutex);
    g_debugConnectionManagerConnectSuppressNavigation = suppressed;
}

bool DebugGetConnectionManagerConnectNavigation(uint8_t& outPane, std::wstring& outName) noexcept
{
    const std::scoped_lock lock(g_debugConnectionManagerConnectMutex);
    if (! g_debugConnectionManagerConnectSeen)
    {
        return false;
    }

    outPane = g_debugConnectionManagerConnectPane;
    outName = g_debugConnectionManagerConnectName;
    return true;
}

void DebugShowFatalErrorDialog(HWND ownerWindow, const wchar_t* caption, const wchar_t* message) noexcept
{
    const AppTheme theme = ResolveConfiguredTheme();
    FatalErrorDialogWindow dialog(ownerWindow, theme, caption ? std::wstring(caption) : std::wstring(), message ? std::wstring(message) : std::wstring());
    static_cast<void>(dialog.ShowModal());
}

bool DebugGetFatalErrorDialogSnapshot(FatalErrorDialogDebugSnapshot& out) noexcept
{
    if (const HWND hwnd = GetFatalErrorDialogHandle(); hwnd && IsWindow(hwnd) != FALSE)
    {
        return SendMessageW(hwnd, kFatalErrorDialogDebugGetSnapshotMessage, 0, reinterpret_cast<LPARAM>(&out)) != FALSE;
    }

    out = {};
    return false;
}

bool DebugScrollFatalErrorDialogByWheelDetents(int detents) noexcept
{
    if (detents == 0)
    {
        return true;
    }

    if (const HWND hwnd = GetFatalErrorDialogHandle(); hwnd && IsWindow(hwnd) != FALSE)
    {
        return SendMessageW(hwnd, kFatalErrorDialogDebugScrollByWheelMessage, static_cast<WPARAM>(detents), 0) != FALSE;
    }

    return false;
}

void DebugResetSessionEndSettingsSaveForSelfTest() noexcept
{
    g_runtimeSettingsSaveOwner.store(RuntimeSettingsSaveOwner::None, std::memory_order_release);
    // A confirmed WM_ENDSESSION permanently commits shutdown in production. The Commands suite keeps
    // the same window alive after exercising that path, so its test-only reset must restore every gate
    // that would otherwise suppress later commands and prompts.
    g_mainWindowCloseCommitted.store(false, std::memory_order_release);
    HostResetPromptShutdown();
    const std::scoped_lock lock(g_debugSessionEndSettingsMutex);
    g_debugSessionEndSettingsWriter   = nullptr;
    g_debugSessionEndSettingsSnapshot = {};
}

void DebugSetSessionEndSettingsWriterForSelfTest(SessionEndSettingsWriterForSelfTest writer) noexcept
{
    const std::scoped_lock lock(g_debugSessionEndSettingsMutex);
    g_debugSessionEndSettingsWriter = writer;
}

SessionEndSettingsDebugSnapshot DebugGetSessionEndSettingsSnapshotForSelfTest()
{
    const std::scoped_lock lock(g_debugSessionEndSettingsMutex);
    return g_debugSessionEndSettingsSnapshot;
}
#endif
// Processes messages for the main window.
LRESULT CALLBACK WndProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam)
{
    switch (message)
    {
        case WM_CREATE: InitPostedPayloadWindow(hWnd); return OnMainWindowCreate(hWnd, reinterpret_cast<const CREATESTRUCTW*>(lParam));
#ifdef ENABLE_TESTS
        case kCommandsSelfTestStartMessage: return RunCommandsSelfTestAndRequestShutdown(hWnd);
#endif
        case WM_COMMAND:
        {
            const RedSalamander::Ui::CommandInvocationSource source = HIWORD(wParam) == 0u && lParam == 0
                                                                          ? RedSalamander::Ui::CommandInvocationSource::ThemeMenu
                                                                          : RedSalamander::Ui::CommandInvocationSource::OtherWmCommand;
            return OnMainWindowCommand(hWnd, LOWORD(wParam), HIWORD(wParam), reinterpret_cast<HWND>(lParam), source);
        }
        case WndMsg::kFunctionBarInvoke: return OnFunctionBarInvoke(hWnd, wParam, lParam);
        case WndMsg::kSettingsApplied: GetThemeCycleOverlay().Hide(); return OnMainWindowSettingsApplied(hWnd);
        case WndMsg::kPluginsChanged: return OnMainWindowPluginsChanged(hWnd);
        case WndMsg::kConnectionManagerConnect: return OnMainWindowConnectionManagerConnect(hWnd, wParam, lParam);
        case WndMsg::kSettingsFileChanged: GetThemeCycleOverlay().Hide(); return OnMainWindowSettingsFileChanged(hWnd, lParam);
        case WndMsg::kTerminalSessionExited:
        {
            auto event = TakeMessagePayload<TerminalEvent>(hWnd, message, lParam);
            if (event)
            {
                GetFolderWindow().HandleTerminalSessionExited(*event);
            }
            return 0;
        }
        case WndMsg::kPreferencesRequestSettingsSnapshot: CaptureRuntimeSettings(hWnd); return 0;
        case WndMsg::kPaneRestoreFolderFocus:
        {
            // A delayed restore posted while a modeless dialog is closing must not
            // reactivate the main window after another top-level window takes focus.
            if (IsWindowEnabled(hWnd) == FALSE)
            {
                return 0;
            }
            if (const HWND activeWindow = GetActiveWindow(); activeWindow && activeWindow != hWnd)
            {
                return 0;
            }
            if (const HWND foregroundWindow = GetForegroundWindow(); foregroundWindow && foregroundWindow != hWnd)
            {
                return 0;
            }
            if (IsIconic(hWnd) != FALSE)
            {
                ShowWindow(hWnd, SW_RESTORE);
            }
            static_cast<void>(SetActiveWindow(hWnd));
            static_cast<void>(Common::RequestForegroundWindow(hWnd));
            RestoreMainWindowFolderFocus(hWnd);
            if (GetFolderWindow().GetFocusedFolderViewHwnd() == nullptr)
            {
                static_cast<void>(GetFolderWindow().TryRestoreActivePaneFolderViewFocus());
            }
            return GetFolderWindow().GetFocusedFolderViewHwnd() != nullptr ? 1 : 0;
        }
        case WM_TIMER: return OnMainWindowTimer(hWnd, static_cast<UINT_PTR>(wParam));
        case WM_NCDESTROY: static_cast<void>(DrainPostedPayloadsForWindow(hWnd)); return DefWindowProcW(hWnd, message, wParam, lParam);
        case WM_NCACTIVATE:
            if (g_hFolderWindow.load(std::memory_order_acquire))
            {
                ApplyTitleBarTheme(hWnd, GetFolderWindow().GetTheme(), wParam != FALSE);
            }
            return DefWindowProcW(hWnd, message, wParam, lParam);
        case WM_SYSCOMMAND: return OnMainWindowSysCommand(hWnd, wParam, lParam);
        case WM_INITMENUPOPUP: OnInitMenuPopup(hWnd, reinterpret_cast<HMENU>(wParam)); return 0;
        case WM_ACTIVATE:
            if (LOWORD(wParam) == WA_INACTIVE)
            {
                GetThemeCycleOverlay().Hide();
            }
            return OnMainWindowActivate(hWnd, LOWORD(wParam));
        case WM_EXITMENULOOP: return OnMainWindowExitMenuLoop(hWnd, static_cast<BOOL>(wParam));
        case WM_SETFOCUS: return OnMainWindowSetFocus(hWnd);
        case WM_PAINT: return OnMainWindowPaint(hWnd);
        case WndMsg::kAppStartupInputReady: return OnMainWindowStartupInputReady(hWnd);
        case WM_MOVE: GetThemeCycleOverlay().OnOwnerGeometryChanged(); return DefWindowProcW(hWnd, message, wParam, lParam);
        case WM_SIZE:
        {
            const LRESULT result = OnMainWindowSize(hWnd, LOWORD(lParam), HIWORD(lParam));
            GetThemeCycleOverlay().OnOwnerAvailabilityChanged();
            GetThemeCycleOverlay().OnOwnerGeometryChanged();
            return result;
        }
        case WM_DPICHANGED:
        {
            const LRESULT result = OnMainWindowDpiChanged(hWnd, static_cast<UINT>(HIWORD(wParam)), reinterpret_cast<const RECT*>(lParam));
            GetThemeCycleOverlay().OnOwnerGeometryChanged();
            return result;
        }
        case WM_DISPLAYCHANGE: GetThemeCycleOverlay().OnOwnerGeometryChanged(); return DefWindowProcW(hWnd, message, wParam, lParam);
        case WM_ENABLE:
        case WM_SHOWWINDOW: GetThemeCycleOverlay().OnOwnerAvailabilityChanged(); return DefWindowProcW(hWnd, message, wParam, lParam);
        case WM_GETMINMAXINFO:
            if (auto* info = reinterpret_cast<MINMAXINFO*>(lParam))
            {
                Common::WindowSizing::ApplyMinimumClientTrackSizeForDips(hWnd, *info, 760, 480);
            }
            return 0;
        case WM_ERASEBKGND: return 1;
        case WM_DEVICECHANGE:
        {
            const HWND folderWindow = g_hFolderWindow.load(std::memory_order_acquire);
            if (folderWindow)
            {
                SendMessageW(folderWindow, WM_DEVICECHANGE, wParam, lParam);
            }
        }
            return DefWindowProcW(hWnd, message, wParam, lParam);
        case kFinalizeMainWindowCloseMessage:
            if (IsWindow(hWnd) != FALSE)
            {
                DestroyWindow(hWnd);
            }
            return 0;
        case WM_QUERYENDSESSION: GetThemeCycleOverlay().Hide(); return OnMainWindowQueryEndSession();
        case WM_ENDSESSION: GetThemeCycleOverlay().Hide(); return OnMainWindowEndSession(hWnd, wParam != FALSE);
        case WM_WTSSESSION_CHANGE: return OnMainWindowSessionChange(wParam);
        case WM_CLOSE: return OnMainWindowClose(hWnd);
        case WM_SETTINGCHANGE:
            GetThemeCycleOverlay().Hide();
            if (const HWND menuBarWindow = GetMainMenuBarHost().GetHwnd(); menuBarWindow && IsWindow(menuBarWindow) != FALSE)
            {
                SendMessageW(menuBarWindow, WM_SETTINGCHANGE, wParam, lParam);
            }
            if (const HWND folderWindow = g_hFolderWindow.load(std::memory_order_acquire); folderWindow && IsWindow(folderWindow) != FALSE)
            {
                SendMessageW(folderWindow, WM_SETTINGCHANGE, wParam, lParam);
            }
            return OnMainWindowThemeChanged(hWnd);
        case WM_THEMECHANGED:
        case WM_DWMCOLORIZATIONCOLORCHANGED:
        case WM_SYSCOLORCHANGE: GetThemeCycleOverlay().Hide(); return OnMainWindowThemeChanged(hWnd);
        case WM_DESTROY: GetThemeCycleOverlay().Hide(); return OnMainWindowDestroy(hWnd);
        default: return DefWindowProcW(hWnd, message, wParam, lParam);
    }
}
