#include "HostServices.h"

#include <algorithm>
#include <atomic>
#include <cstring>
#include <cwctype>
#include <deque>
#include <filesystem>
#include <format>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>

#include <objbase.h>
#include <shellapi.h>

#pragma warning(push)
// (C6297) Arithmetic overflow. Results might not be an expected value.
// (C28182) Dereferencing NULL pointer.
#pragma warning(disable : 6297 28182)
#include <yyjson.h>
#pragma warning(pop)

#include "ConnectionCredentialPromptDialog.h"
#include "ConnectionManagerWindow.h"
#include "ConnectionProfileUtils.h"
#include "ConnectionSecrets.h"
#include "FileOperationBandwidth.h"
#include "FolderWindow.h"
#include "Helpers.h"
#include "SettingsHotReload.h"
#include "SettingsStore.h"
#include "ThroughputParsing.h"
#include "Ui/AlertOverlayTheme.h"
#include "Ui/AlertOverlayWindow.h"
#include "WindowMessages.h"
#include "WindowsHello.h"
#include "resource.h"

// Globals owned by RedSalamander.cpp.
namespace
{
std::atomic<FolderWindow*> g_hostFolderWindow{nullptr};
std::atomic<std::atomic<HWND>*> g_hostFolderWindowHwnd{nullptr};
std::atomic<Common::Settings::Settings*> g_hostSettings{nullptr};
std::atomic_bool g_hostPromptShutdown{false};
#ifdef ENABLE_TESTS
std::atomic<LPARAM> g_testLastSynchronousPayloadToken{0};
#endif
// Blocking prompts whose nested loop is running (I35 R8.4: a decision mirror never appears above one).
std::atomic<uint32_t> g_hostBlockingPromptDepth{0u};

template <typename T> [[nodiscard]] T& RequireHostDependency(const std::atomic<T*>& dependency) noexcept
{
    T* value = dependency.load(std::memory_order_acquire);
    if (! value)
    {
        std::terminate();
    }
    return *value;
}

[[nodiscard]] FolderWindow& HostFolderWindow() noexcept
{
    return RequireHostDependency(g_hostFolderWindow);
}

[[nodiscard]] std::atomic<HWND>& HostFolderWindowHwnd() noexcept
{
    return RequireHostDependency(g_hostFolderWindowHwnd);
}

[[nodiscard]] Common::Settings::Settings& HostSettings() noexcept
{
    return RequireHostDependency(g_hostSettings);
}
} // namespace

namespace
{
constexpr uint32_t kPromptOptionLinks     = 0xF001u;
constexpr uint32_t kPromptOptionVerify    = 0xF002u;
constexpr uint32_t kPromptOptionExecution = 0xF003u;
constexpr uint32_t kPromptOptionBandwidth = 0xF004u;
constexpr uint32_t kPromptEditBandwidth   = 0xF005u;
constexpr uint32_t kPromptOptionCollision = 0xF006u;

[[nodiscard]] std::vector<RedSalamander::Ui::AlertOptionChoice> BuildFileOperationBandwidthChoices(uint64_t selectedLimit)
{
    std::vector<RedSalamander::Ui::AlertOptionChoice> choices;
    choices.reserve(FileOperations::kBandwidthPresets.size() + 1u);
    for (const auto& preset : FileOperations::kBandwidthPresets)
        choices.push_back({preset.bytesPerSecond, LoadStringResource(nullptr, preset.labelId)});
    if (std::ranges::find(choices, selectedLimit, &RedSalamander::Ui::AlertOptionChoice::value) == choices.end())
        choices.push_back({selectedLimit, Common::Parsing::FormatBinaryThroughputText(selectedLimit)});
    return choices;
}

template <typename Prompt> [[nodiscard]] HRESULT RunCredentialInteraction(HostCredentialWaitObserver observer, Prompt&& prompt) noexcept
{
    if (! observer.notify)
        return prompt();
    observer.notify(observer.context, true);
    const auto leave = wil::scope_exit([observer]() noexcept { observer.notify(observer.context, false); });
    return prompt();
}

struct PendingAlert
{
    HostAlertRequest request{};
    void* cookie = nullptr;
    std::wstring title;
    std::wstring message;
};

struct PendingClearAlert
{
    HostAlertScope scope = HOST_ALERT_SCOPE_APPLICATION;
    void* cookie         = nullptr;
};

struct PendingPrompt
{
    HostPromptRequest request{};
    void* cookie             = nullptr;
    HostPromptResult* result = nullptr;
    HRESULT* dispatchResult  = nullptr;
    std::wstring title;
    std::wstring message;
};

struct PendingConnectionManager
{
    HostConnectionManagerRequest request{};
    HostConnectionManagerResult* result = nullptr;
    HRESULT* dispatchResult             = nullptr;
    std::wstring filterPluginId;
};

template <typename T> [[nodiscard]] HRESULT SendSynchronousHostPayload(HWND window, UINT message, std::unique_ptr<T> payload) noexcept
{
    HRESULT dispatchResult  = E_PENDING;
    payload->dispatchResult = &dispatchResult;
    static_cast<void>(SendMessagePayload(window, message, 0, std::move(payload)));
    // A default window procedure or payload-registration failure must not look like S_OK.
    return dispatchResult == E_PENDING ? E_NOTIMPL : dispatchResult;
}

struct PendingConnectionSecret
{
    PendingConnectionSecret()                                          = default;
    PendingConnectionSecret(const PendingConnectionSecret&)            = delete;
    PendingConnectionSecret& operator=(const PendingConnectionSecret&) = delete;
    PendingConnectionSecret(PendingConnectionSecret&&)                 = delete;
    PendingConnectionSecret& operator=(PendingConnectionSecret&&)      = delete;

    std::wstring connectionName;
    HostConnectionSecretKind kind = HOST_CONNECTION_SECRET_PASSWORD;
    HWND ownerWindow              = nullptr;
    wchar_t** secretOut           = nullptr;
    HRESULT* dispatchResult       = nullptr;
    HostCredentialWaitObserver waitObserver{};
};

struct PendingSetConnectionSecret
{
    std::wstring connectionName;
    HostConnectionSecretKind kind = HOST_CONNECTION_SECRET_PASSWORD;
    std::wstring secret;
    BOOL persist            = FALSE;
    HRESULT* dispatchResult = nullptr;
};

struct PendingDeleteConnectionSecret
{
    std::wstring connectionName;
    HostConnectionSecretKind kind = HOST_CONNECTION_SECRET_PASSWORD;
    BOOL deletePersisted          = FALSE;
    HRESULT* dispatchResult       = nullptr;
};

struct PendingConnectionJson
{
    PendingConnectionJson()                                        = default;
    PendingConnectionJson(const PendingConnectionJson&)            = delete;
    PendingConnectionJson& operator=(const PendingConnectionJson&) = delete;
    PendingConnectionJson(PendingConnectionJson&&)                 = delete;
    PendingConnectionJson& operator=(PendingConnectionJson&&)      = delete;

    std::wstring connectionName;
    char** jsonOut          = nullptr;
    HRESULT* dispatchResult = nullptr;
};

struct PendingClearConnectionSecretCache
{
    std::wstring connectionName;
    HostConnectionSecretKind kind = HOST_CONNECTION_SECRET_PASSWORD;
    HRESULT* dispatchResult       = nullptr;
};

struct PendingUpgradeFtpAnonymousToPassword
{
    std::wstring connectionName;
    HWND ownerWindow        = nullptr;
    HRESULT* dispatchResult = nullptr;
    HostCredentialWaitObserver waitObserver{};
};

struct PendingExecuteInPane
{
    HostPaneExecuteFlags flags = HOST_PANE_EXECUTE_FLAG_NONE;
    std::wstring folderPath;
    std::wstring focusItemDisplayName;
    unsigned int folderViewCommandId = 0;
};

struct PendingOpenViewer
{
    std::wstring pluginId;
    HWND ownerWindow = nullptr;
    wil::com_ptr<IFileSystem> fileSystem;
    std::wstring fileSystemName;
    std::wstring focusedPath;
    std::vector<std::wstring> selectionStorage;
    std::vector<const wchar_t*> selectionPointers;
    std::vector<std::wstring> otherFilesStorage;
    std::vector<const wchar_t*> otherFilePointers;
    unsigned long focusedOtherFileIndex = 0;
    uint32_t viewerFlags                = 0;
    HRESULT* dispatchResult             = nullptr;
};

[[nodiscard]] bool IsAutomationModeFromCommandLine() noexcept
{
    static std::once_flag initOnce;
    static bool cached = false;

    std::call_once(initOnce,
                   []() noexcept
    {
        bool result = false;

        int argc = 0;
        wil::unique_hlocal_ptr<wchar_t*> argv(::CommandLineToArgvW(::GetCommandLineW(), &argc));
        if (argv && argc > 1)
        {
            constexpr std::wstring_view kArgs[] = {
                L"--selftest",
                L"--compare-selftest",
                L"--commands-selftest",
                L"--fileops-selftest",
            };

            for (int i = 1; i < argc && ! result; ++i)
            {
                const wchar_t* arg = argv.get()[i];
                if (! arg || arg[0] == L'\0')
                {
                    continue;
                }

                const std::wstring_view argView(arg);
                for (const std::wstring_view needle : kArgs)
                {
                    if (OrdinalString::EqualsNoCase(argView, needle))
                    {
                        result = true;
                        break;
                    }
                }
            }
        }

        cached = result;
    });

    return cached;
}

FolderView::OverlaySeverity ToFolderOverlaySeverity(HostAlertSeverity severity) noexcept
{
    switch (severity)
    {
        case HOST_ALERT_ERROR: return FolderView::OverlaySeverity::Error;
        case HOST_ALERT_WARNING: return FolderView::OverlaySeverity::Warning;
        case HOST_ALERT_INFO: return FolderView::OverlaySeverity::Information;
        case HOST_ALERT_BUSY: return FolderView::OverlaySeverity::Busy;
        default: return FolderView::OverlaySeverity::Error;
    }
}

[[nodiscard]] HostPromptResult DefaultPromptResultForButtons(HostPromptButtons buttons) noexcept
{
    switch (buttons)
    {
        case HOST_PROMPT_BUTTONS_OK: return HOST_PROMPT_RESULT_OK;
        case HOST_PROMPT_BUTTONS_OK_CANCEL: return HOST_PROMPT_RESULT_OK;
        case HOST_PROMPT_BUTTONS_YES_NO: return HOST_PROMPT_RESULT_YES;
        case HOST_PROMPT_BUTTONS_YES_NO_CANCEL: return HOST_PROMPT_RESULT_YES;
        default: return HOST_PROMPT_RESULT_OK;
    }
}

[[nodiscard]] HostPromptResult EscapePromptResultForButtons(HostPromptButtons buttons) noexcept
{
    switch (buttons)
    {
        case HOST_PROMPT_BUTTONS_OK: return HOST_PROMPT_RESULT_OK;
        case HOST_PROMPT_BUTTONS_OK_CANCEL: return HOST_PROMPT_RESULT_CANCEL;
        case HOST_PROMPT_BUTTONS_YES_NO: return HOST_PROMPT_RESULT_NO;
        case HOST_PROMPT_BUTTONS_YES_NO_CANCEL: return HOST_PROMPT_RESULT_CANCEL;
        default: return HOST_PROMPT_RESULT_CANCEL;
    }
}

[[nodiscard]] bool PromptButtonsSupportResult(HostPromptButtons buttons, HostPromptResult result) noexcept
{
    switch (buttons)
    {
        case HOST_PROMPT_BUTTONS_OK: return result == HOST_PROMPT_RESULT_OK;
        case HOST_PROMPT_BUTTONS_OK_CANCEL: return result == HOST_PROMPT_RESULT_OK || result == HOST_PROMPT_RESULT_CANCEL;
        case HOST_PROMPT_BUTTONS_YES_NO: return result == HOST_PROMPT_RESULT_YES || result == HOST_PROMPT_RESULT_NO;
        case HOST_PROMPT_BUTTONS_YES_NO_CANCEL:
            return result == HOST_PROMPT_RESULT_YES || result == HOST_PROMPT_RESULT_NO || result == HOST_PROMPT_RESULT_CANCEL;
        default: return false;
    }
}

[[nodiscard]] HWND GetInitializedHostWindow() noexcept
{
    const HWND hostWindow = HostFolderWindowHwnd().load(std::memory_order_acquire);
    if (! hostWindow || ! IsWindow(hostWindow))
    {
        return nullptr;
    }

    return hostWindow;
}

[[nodiscard]] bool IsCurrentThreadWindowThread(HWND window) noexcept
{
    if (! window)
    {
        return false;
    }

    const DWORD windowThreadId = GetWindowThreadProcessId(window, nullptr);
    return windowThreadId != 0 && windowThreadId == GetCurrentThreadId();
}

[[nodiscard]] HRESULT EnsureHostUiThreadReady(HWND& hostWindow) noexcept
{
    hostWindow = GetInitializedHostWindow();
    if (! hostWindow)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
    }

    if (! IsCurrentThreadWindowThread(hostWindow))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_THREAD_ID);
    }

    return S_OK;
}

[[nodiscard]] HRESULT EnsureHostUiThreadReady() noexcept
{
    HWND hostWindow = nullptr;
    return EnsureHostUiThreadReady(hostWindow);
}

[[nodiscard]] std::optional<FolderWindow::Pane> ResolveHostPaneCookie(void* cookie) noexcept
{
    switch (reinterpret_cast<uintptr_t>(cookie))
    {
        case HOST_PANE_COOKIE_LEFT: return FolderWindow::Pane::Left;
        case HOST_PANE_COOKIE_RIGHT: return FolderWindow::Pane::Right;
        default: return std::nullopt;
    }
}

[[nodiscard]] FolderWindow::Pane ResolvePaneScopeTarget(void* cookie) noexcept
{
    return ResolveHostPaneCookie(cookie).value_or(HostFolderWindow().GetFocusedPane());
}

HWND ResolvePromptTargetWindow(const HostPromptRequest& request, void* cookie) noexcept
{
    if (request.scope == HOST_ALERT_SCOPE_WINDOW && request.targetWindow && IsWindow(request.targetWindow))
    {
        return request.targetWindow;
    }

    const HWND hostWindow = GetInitializedHostWindow();

    if (request.scope == HOST_ALERT_SCOPE_PANE_CONTENT || request.scope == HOST_ALERT_SCOPE_PANE)
    {
        if (hostWindow && IsCurrentThreadWindowThread(hostWindow))
        {
            const FolderWindow::Pane pane = ResolvePaneScopeTarget(cookie);
            const HWND folderView         = HostFolderWindow().GetFolderViewHwnd(pane);
            if (folderView && IsWindow(folderView))
            {
                return folderView;
            }
        }
    }

    return hostWindow;
}

RedSalamander::Ui::AlertSeverity ToUiAlertSeverity(HostAlertSeverity severity) noexcept
{
    switch (severity)
    {
        case HOST_ALERT_WARNING: return RedSalamander::Ui::AlertSeverity::Warning;
        case HOST_ALERT_INFO: return RedSalamander::Ui::AlertSeverity::Info;
        case HOST_ALERT_BUSY: return RedSalamander::Ui::AlertSeverity::Busy;
        case HOST_ALERT_ERROR:
        default: return RedSalamander::Ui::AlertSeverity::Error;
    }
}

RedSalamander::Ui::AlertTheme BuildHostAlertTheme() noexcept
{
    AppTheme theme = ResolveAppTheme(ThemeMode::System, L"HostServices");
    if (const HWND hostWindow = GetInitializedHostWindow(); hostWindow && IsCurrentThreadWindowThread(hostWindow))
    {
        theme = HostFolderWindow().GetTheme();
    }

    return RedSalamander::Ui::MakeAlertTheme(theme);
}

} // namespace

class HostServices final : public IHost,
                           public IHostAlerts,
                           public IHostPrompts,
                           public IHostConnections,
                           public IHostPaneExecute,
                           public IHostViewers,
                           public IHostViewerActions
{
public:
    HostServices() noexcept : _refCount(1)
    {
    }

    ~HostServices() noexcept
    {
        clearAllSessionSecrets();
    }

    void ClearConnectionSessionState() noexcept
    {
        clearAllSessionSecrets();
    }

    void ShutdownUiOverlays() noexcept
    {
        auto applicationOverlay = std::move(_applicationOverlay);
        auto windowOverlays     = std::move(_windowOverlays);
        _windowOverlays.clear();

        if (applicationOverlay)
        {
            applicationOverlay->Hide();
        }
        for (auto& [hwnd, overlay] : windowOverlays)
        {
            static_cast<void>(hwnd);
            if (overlay)
            {
                overlay->Hide();
            }
        }
    }
#ifdef ENABLE_TESTS
    [[nodiscard]] size_t DebugWindowAlertOverlayCount() const noexcept
    {
        return _windowOverlays.size();
    }
#endif

    HostServices(const HostServices&)            = delete;
    HostServices(HostServices&&)                 = delete;
    HostServices& operator=(const HostServices&) = delete;
    HostServices& operator=(HostServices&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override
    {
        if (! ppvObject)
        {
            return E_POINTER;
        }

        if (riid == IID_IUnknown || riid == __uuidof(IHost))
        {
            *ppvObject = static_cast<IHost*>(this);
            AddRef();
            return S_OK;
        }

        if (riid == __uuidof(IHostAlerts))
        {
            *ppvObject = static_cast<IHostAlerts*>(this);
            AddRef();
            return S_OK;
        }

        if (riid == __uuidof(IHostPrompts))
        {
            *ppvObject = static_cast<IHostPrompts*>(this);
            AddRef();
            return S_OK;
        }

        if (riid == __uuidof(IHostConnections))
        {
            *ppvObject = static_cast<IHostConnections*>(this);
            AddRef();
            return S_OK;
        }

        if (riid == __uuidof(IHostPaneExecute))
        {
            *ppvObject = static_cast<IHostPaneExecute*>(this);
            AddRef();
            return S_OK;
        }

        if (riid == __uuidof(IHostViewers))
        {
            *ppvObject = static_cast<IHostViewers*>(this);
            AddRef();
            return S_OK;
        }

        if (riid == __uuidof(IHostViewerActions))
        {
            *ppvObject = static_cast<IHostViewerActions*>(this);
            AddRef();
            return S_OK;
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() override
    {
        return ++_refCount;
    }

    ULONG STDMETHODCALLTYPE Release() override
    {
        // Process-lifetime singleton; never delete.
        return --_refCount;
    }

    HRESULT STDMETHODCALLTYPE ShowAlert(const HostAlertRequest* request, void* cookie) noexcept override
    {
        if (! request)
        {
            return E_POINTER;
        }

        if (request->sizeBytes < sizeof(HostAlertRequest))
        {
            return E_INVALIDARG;
        }

        if (! request->message || request->message[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data     = std::make_unique<PendingAlert>();
            data->request = *request;
            data->cookie  = cookie;
            if (request->title)
            {
                data->title = request->title;
            }
            data->message = request->message;

            data->request.title   = data->title.empty() ? nullptr : data->title.c_str();
            data->request.message = data->message.c_str();

            if (! PostMessagePayload(hostWindow, WndMsg::kHostShowAlert, 0, std::move(data)))
            {
                const DWORD lastError = GetLastError();
                return lastError != 0 ? HRESULT_FROM_WIN32(lastError) : E_FAIL;
            }

            return S_OK;
        }

        return ShowAlertOnUiThread(*request, cookie);
    }

    HRESULT STDMETHODCALLTYPE ClearAlert(HostAlertScope scope, void* cookie) noexcept override
    {
        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data    = std::make_unique<PendingClearAlert>();
            data->scope  = scope;
            data->cookie = cookie;

            if (! PostMessagePayload(hostWindow, WndMsg::kHostClearAlert, 0, std::move(data)))
            {
                const DWORD lastError = GetLastError();
                return lastError != 0 ? HRESULT_FROM_WIN32(lastError) : E_FAIL;
            }

            return S_OK;
        }

        return ClearAlertOnUiThread(scope, cookie);
    }

    HRESULT STDMETHODCALLTYPE ShowPrompt(const HostPromptRequest* request, void* cookie, HostPromptResult* result) noexcept override
    {
        if (! request || ! result)
        {
            return E_POINTER;
        }

        if (request->sizeBytes < sizeof(HostPromptRequest))
        {
            return E_INVALIDARG;
        }

        if (! request->message || request->message[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        if (request->fileOperationOptions)
        {
            const HostFileOperationPromptOptions& options = *request->fileOperationOptions;
            const bool validPresentation = request->presentation == HOST_PROMPT_PRESENTATION_COPY || request->presentation == HOST_PROMPT_PRESENTATION_MOVE;
            const bool validLinkPolicy   = options.linkPolicy == HOST_FILE_OPERATION_LINK_PRESERVE || options.linkPolicy == HOST_FILE_OPERATION_LINK_SKIP;
            const bool validExecution =
                options.executionMode == HOST_FILE_OPERATION_EXECUTION_QUEUE || options.executionMode == HOST_FILE_OPERATION_EXECUTION_PARALLEL;
            const bool validVerificationAvailability = options.verificationAvailability == HOST_FILE_OPERATION_VERIFICATION_SUPPORTED ||
                                                       options.verificationAvailability == HOST_FILE_OPERATION_VERIFICATION_UNSUPPORTED ||
                                                       options.verificationAvailability == HOST_FILE_OPERATION_VERIFICATION_CHECK_DURING_OPERATION ||
                                                       options.verificationAvailability == HOST_FILE_OPERATION_VERIFICATION_NOT_APPLICABLE;
            if (options.sizeBytes < sizeof(HostFileOperationPromptOptions) || ! validPresentation || ! validLinkPolicy || ! validExecution ||
                ! validVerificationAvailability || options.verifyAfterCopy > 1u || options.clipboardMoveConsumesCutList > 1u ||
                options.collisionPolicy > HOST_FILE_OPERATION_COLLISION_REPLACE_OLDER)
            {
                return E_INVALIDARG;
            }
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data     = std::make_unique<PendingPrompt>();
            data->request = *request;
            data->cookie  = cookie;
            data->result  = result;
            if (request->title)
            {
                data->title = request->title;
            }
            data->message = request->message;

            data->request.title   = data->title.empty() ? nullptr : data->title.c_str();
            data->request.message = data->message.c_str();

            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostShowPrompt, std::move(data));
        }

        return ShowPromptOnUiThread(*request, cookie, result);
    }

    HRESULT STDMETHODCALLTYPE ShowConnectionManager(const HostConnectionManagerRequest* request, HostConnectionManagerResult* result) noexcept override
    {
        if (! request || ! result)
        {
            return E_POINTER;
        }

        if (request->sizeBytes < sizeof(HostConnectionManagerRequest))
        {
            return E_INVALIDARG;
        }

        const uint32_t resultCapacity = result->sizeBytes;
        if (resultCapacity < sizeof(HostConnectionManagerResult))
        {
            return E_INVALIDARG;
        }

        result->sizeBytes      = sizeof(HostConnectionManagerResult);
        result->connectionName = nullptr;

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data     = std::make_unique<PendingConnectionManager>();
            data->request = *request;
            data->result  = result;
            if (request->filterPluginId)
            {
                data->filterPluginId = request->filterPluginId;
            }
            data->request.filterPluginId = data->filterPluginId.empty() ? nullptr : data->filterPluginId.c_str();

            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostShowConnectionManager, std::move(data));
        }

        return ShowConnectionManagerOnUiThread(*request, result);
    }

    HRESULT STDMETHODCALLTYPE GetConnectionJsonUtf8(const wchar_t* connectionName, char** jsonUtf8) noexcept override
    {
        if (! jsonUtf8)
        {
            return E_POINTER;
        }
        *jsonUtf8 = nullptr;

        if (! connectionName || connectionName[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data            = std::make_unique<PendingConnectionJson>();
            data->connectionName = connectionName;
            data->jsonOut        = jsonUtf8;
            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostGetConnectionJsonUtf8, std::move(data));
        }

        return BuildConnectionJsonUtf8(connectionName, jsonUtf8);
    }

    HRESULT STDMETHODCALLTYPE GetConnectionSecret(const wchar_t* connectionName,
                                                  HostConnectionSecretKind kind,
                                                  HWND ownerWindow,
                                                  wchar_t** secretOut) noexcept override
    {
        if (! secretOut)
        {
            return E_POINTER;
        }
        *secretOut = nullptr;

        if (! connectionName || connectionName[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data            = std::make_unique<PendingConnectionSecret>();
            data->connectionName = connectionName;
            data->kind           = kind;
            data->ownerWindow    = ownerWindow;
            data->secretOut      = secretOut;
            data->waitObserver   = ScopedHostCredentialWaitObserver::Capture();
            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostGetConnectionSecret, std::move(data));
        }

        return GetConnectionSecretOnUiThread(connectionName, kind, ownerWindow, secretOut, ScopedHostCredentialWaitObserver::Capture());
    }

    HRESULT STDMETHODCALLTYPE SetConnectionSecret(const wchar_t* connectionName,
                                                  HostConnectionSecretKind kind,
                                                  const wchar_t* secret,
                                                  BOOL persist) noexcept override
    {
        if (! connectionName || connectionName[0] == L'\0' || ! secret)
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data            = std::make_unique<PendingSetConnectionSecret>();
            data->connectionName = connectionName;
            data->kind           = kind;
            data->secret         = secret;
            data->persist        = persist;
            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostSetConnectionSecret, std::move(data));
        }

        return SetConnectionSecretOnUiThread(connectionName, kind, secret, persist);
    }

    HRESULT STDMETHODCALLTYPE DeleteConnectionSecret(const wchar_t* connectionName, HostConnectionSecretKind kind, BOOL deletePersisted) noexcept override
    {
        if (! connectionName || connectionName[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data             = std::make_unique<PendingDeleteConnectionSecret>();
            data->connectionName  = connectionName;
            data->kind            = kind;
            data->deletePersisted = deletePersisted;
            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostDeleteConnectionSecret, std::move(data));
        }

        return DeleteConnectionSecretOnUiThread(connectionName, kind, deletePersisted);
    }

    HRESULT STDMETHODCALLTYPE PromptForConnectionSecret(const wchar_t* connectionName,
                                                        HostConnectionSecretKind kind,
                                                        HWND ownerWindow,
                                                        wchar_t** secretOut) noexcept override
    {
        if (! secretOut)
        {
            return E_POINTER;
        }
        *secretOut = nullptr;

        if (! connectionName || connectionName[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data            = std::make_unique<PendingConnectionSecret>();
            data->connectionName = connectionName;
            data->kind           = kind;
            data->ownerWindow    = ownerWindow;
            data->secretOut      = secretOut;
            data->waitObserver   = ScopedHostCredentialWaitObserver::Capture();
            const HRESULT hr     = SendSynchronousHostPayload(hostWindow, WndMsg::kHostPromptConnectionSecret, std::move(data));
            if (FAILED(hr) || hr == S_FALSE)
            {
                return hr;
            }
            return S_OK;
        }

        return PromptForConnectionSecretOnUiThread(connectionName, kind, ownerWindow, secretOut, ScopedHostCredentialWaitObserver::Capture());
    }

    HRESULT STDMETHODCALLTYPE ClearCachedConnectionSecret(const wchar_t* connectionName, HostConnectionSecretKind kind) noexcept override
    {
        if (! connectionName || connectionName[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data            = std::make_unique<PendingClearConnectionSecretCache>();
            data->connectionName = connectionName;
            data->kind           = kind;
            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostClearCachedConnectionSecret, std::move(data));
        }

        return ClearCachedConnectionSecretOnUiThread(connectionName, kind);
    }

    HRESULT STDMETHODCALLTYPE UpgradeFtpAnonymousToPassword(const wchar_t* connectionName, HWND ownerWindow) noexcept override
    {
        if (! connectionName || connectionName[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data            = std::make_unique<PendingUpgradeFtpAnonymousToPassword>();
            data->connectionName = connectionName;
            data->ownerWindow    = ownerWindow;
            data->waitObserver   = ScopedHostCredentialWaitObserver::Capture();
            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostUpgradeFtpAnonymousToPassword, std::move(data));
        }

        return UpgradeFtpAnonymousToPasswordOnUiThread(connectionName, ownerWindow, ScopedHostCredentialWaitObserver::Capture());
    }

    HRESULT STDMETHODCALLTYPE ExecuteViewerAction(const HostViewerActionRequest* request, uint64_t* taskId) noexcept override
    {
        if (taskId)
            *taskId = 0u;
        if (! request)
            return E_POINTER;
        if (request->sizeBytes < sizeof(HostViewerActionRequest) || ! request->fileSystem || ! request->paths || ! request->pathCount ||
            request->pathCount > 128u ||
            (request->action != HOST_VIEWER_OPEN_OTHER_PANE && request->action != HOST_VIEWER_OPEN_FOCUS_PANE && request->action != HOST_VIEWER_RECYCLE &&
             request->action != HOST_VIEWER_DELETE) ||
            ((request->action == HOST_VIEWER_OPEN_OTHER_PANE || request->action == HOST_VIEWER_OPEN_FOCUS_PANE) && request->pathCount != 1u))
            return E_INVALIDARG;
        if (request->focusItemDisplayName)
        {
            const size_t length = wcsnlen_s(request->focusItemDisplayName, 32769u);
            if (! length || length > 32768u || std::wstring_view(request->focusItemDisplayName, length).find_first_of(L"/\\") != std::wstring_view::npos ||
                (request->action != HOST_VIEWER_OPEN_OTHER_PANE && request->action != HOST_VIEWER_OPEN_FOCUS_PANE))
                return E_INVALIDARG;
        }
        for (uint32_t index = 0u; index < request->pathCount; ++index)
            if (! request->paths[index] || ! request->paths[index][0] || wcsnlen_s(request->paths[index], 32769u) > 32768u)
                return E_INVALIDARG;
        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        // This optional service is synchronous on the host UI thread. No borrowed request
        // or provider pointer is queued across threads or allowed to outlive plugin teardown.
        if (! IsCurrentThreadWindowThread(hostWindow))
            return RPC_E_WRONG_THREAD;
        return HostFolderWindow().ExecuteViewerAction(*request, taskId);
    }

    HRESULT STDMETHODCALLTYPE ExecuteInActivePane(const HostPaneExecuteRequest* request) noexcept override
    {
        if (! request)
        {
            return E_POINTER;
        }

        if (request->sizeBytes < sizeof(HostPaneExecuteRequest))
        {
            return E_INVALIDARG;
        }

        if (! request->folderPath || request->folderPath[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        std::wstring_view focusName;
        if (request->focusItemDisplayName)
        {
            focusName = request->focusItemDisplayName;
            if (focusName.empty())
            {
                return E_INVALIDARG;
            }
            if (focusName.find_first_of(L"/\\") != std::wstring_view::npos)
            {
                return E_INVALIDARG;
            }
        }

        if (request->folderViewCommandId > 0xFFFFu)
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data                 = std::make_unique<PendingExecuteInPane>();
            data->flags               = request->flags;
            data->folderViewCommandId = request->folderViewCommandId;
            data->folderPath          = request->folderPath;
            if (! focusName.empty())
            {
                data->focusItemDisplayName.assign(focusName);
            }

            if (! PostMessagePayload(hostWindow, WndMsg::kHostExecuteInPane, 0, std::move(data)))
            {
                const DWORD lastError = GetLastError();
                return lastError != 0 ? HRESULT_FROM_WIN32(lastError) : E_FAIL;
            }

            return S_OK;
        }

        const bool activateWindow = (request->flags & HOST_PANE_EXECUTE_FLAG_ACTIVATE_WINDOW) != 0;
        return HostFolderWindow().ExecuteInActivePane(std::filesystem::path(request->folderPath), focusName, request->folderViewCommandId, activateWindow);
    }

    HRESULT STDMETHODCALLTYPE OpenViewer(const HostViewerOpenRequest* request) noexcept override
    {
        if (! request)
        {
            return E_POINTER;
        }

        if (request->sizeBytes < sizeof(HostViewerOpenRequest))
        {
            return E_INVALIDARG;
        }

        if (! request->pluginId || request->pluginId[0] == L'\0' || ! request->fileSystem || ! request->focusedPath || request->focusedPath[0] == L'\0')
        {
            return E_INVALIDARG;
        }

        if ((request->selectionCount > 0 && ! request->selectionPaths) || (request->otherFileCount > 0 && ! request->otherFiles))
        {
            return E_INVALIDARG;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        if (! IsCurrentThreadWindowThread(hostWindow))
        {
            auto data                   = std::make_unique<PendingOpenViewer>();
            data->pluginId              = request->pluginId;
            data->ownerWindow           = request->ownerWindow;
            data->fileSystem            = request->fileSystem;
            data->fileSystemName        = request->fileSystemName ? request->fileSystemName : L"";
            data->focusedPath           = request->focusedPath;
            data->focusedOtherFileIndex = request->focusedOtherFileIndex;
            data->viewerFlags           = request->viewerFlags;

            if (request->selectionPaths && request->selectionCount > 0)
            {
                data->selectionStorage.reserve(request->selectionCount);
                for (unsigned long i = 0; i < request->selectionCount; ++i)
                {
                    const wchar_t* path = request->selectionPaths[i];
                    if (path && path[0] != L'\0')
                    {
                        data->selectionStorage.emplace_back(path);
                    }
                }

                data->selectionPointers.reserve(data->selectionStorage.size());
                for (const auto& path : data->selectionStorage)
                {
                    data->selectionPointers.push_back(path.c_str());
                }
            }

            if (request->otherFiles && request->otherFileCount > 0)
            {
                data->otherFilesStorage.reserve(request->otherFileCount);
                for (unsigned long i = 0; i < request->otherFileCount; ++i)
                {
                    const wchar_t* path = request->otherFiles[i];
                    if (path && path[0] != L'\0')
                    {
                        data->otherFilesStorage.emplace_back(path);
                    }
                }

                data->otherFilePointers.reserve(data->otherFilesStorage.size());
                for (const auto& path : data->otherFilesStorage)
                {
                    data->otherFilePointers.push_back(path.c_str());
                }
            }

            return SendSynchronousHostPayload(hostWindow, WndMsg::kHostOpenViewer, std::move(data));
        }

        ViewerOpenContext context{.sizeBytes = sizeof(ViewerOpenContext)};
        context.ownerWindow           = request->ownerWindow;
        context.fileSystem            = request->fileSystem;
        context.fileSystemName        = request->fileSystemName;
        context.focusedPath           = request->focusedPath;
        context.selectionPaths        = request->selectionPaths;
        context.selectionCount        = request->selectionCount;
        context.otherFiles            = request->otherFiles;
        context.otherFileCount        = request->otherFileCount;
        context.focusedOtherFileIndex = request->focusedOtherFileIndex;
        context.flags                 = static_cast<ViewerOpenFlags>(request->viewerFlags);
        return HostFolderWindow().OpenViewerWithPlugin(request->pluginId, context);
    }

    bool TryHandleMessage(HWND hwnd, UINT message, WPARAM /*wParam*/, LPARAM lParam, LRESULT& result) noexcept
    {
#ifdef ENABLE_TESTS
        if (message == WndMsg::kHostShowPrompt || message == WndMsg::kHostShowConnectionManager || message == WndMsg::kHostGetConnectionJsonUtf8 ||
            message == WndMsg::kHostGetConnectionSecret || message == WndMsg::kHostSetConnectionSecret || message == WndMsg::kHostDeleteConnectionSecret ||
            message == WndMsg::kHostPromptConnectionSecret || message == WndMsg::kHostClearCachedConnectionSecret ||
            message == WndMsg::kHostUpgradeFtpAnonymousToPassword || message == WndMsg::kHostOpenViewer)
        {
            g_testLastSynchronousPayloadToken.store(lParam, std::memory_order_release);
        }
#endif
        if (message == WndMsg::kHostShowAlert)
        {
            auto data = TakeMessagePayload<PendingAlert>(hwnd, message, lParam);
            if (! data)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            static_cast<void>(ShowAlertOnUiThread(data->request, data->cookie));
            result = 0;
            return true;
        }

        if (message == WndMsg::kHostClearAlert)
        {
            auto data = TakeMessagePayload<PendingClearAlert>(hwnd, message, lParam);
            if (! data)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            static_cast<void>(ClearAlertOnUiThread(data->scope, data->cookie));
            result = 0;
            return true;
        }

        if (message == WndMsg::kHostShowPrompt)
        {
            auto data = TakeMessagePayload<PendingPrompt>(hwnd, message, lParam);
            if (! data || ! data->result || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult = ShowPromptOnUiThread(data->request, data->cookie, data->result);
            result                = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostShowConnectionManager)
        {
            auto data = TakeMessagePayload<PendingConnectionManager>(hwnd, message, lParam);
            if (! data || ! data->result || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult = ShowConnectionManagerOnUiThread(data->request, data->result);
            result                = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostGetConnectionJsonUtf8)
        {
            auto data = TakeMessagePayload<PendingConnectionJson>(hwnd, message, lParam);
            if (! data || ! data->jsonOut || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult = BuildConnectionJsonUtf8(data->connectionName.c_str(), data->jsonOut);
            result                = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostGetConnectionSecret)
        {
            auto data = TakeMessagePayload<PendingConnectionSecret>(hwnd, message, lParam);
            if (! data || ! data->secretOut || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult =
                GetConnectionSecretOnUiThread(data->connectionName.c_str(), data->kind, data->ownerWindow, data->secretOut, data->waitObserver);
            result = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostSetConnectionSecret)
        {
            auto data = TakeMessagePayload<PendingSetConnectionSecret>(hwnd, message, lParam);
            if (! data || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult = SetConnectionSecretOnUiThread(data->connectionName.c_str(), data->kind, data->secret.c_str(), data->persist);
            result                = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostDeleteConnectionSecret)
        {
            auto data = TakeMessagePayload<PendingDeleteConnectionSecret>(hwnd, message, lParam);
            if (! data || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult = DeleteConnectionSecretOnUiThread(data->connectionName.c_str(), data->kind, data->deletePersisted);
            result                = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostPromptConnectionSecret)
        {
            auto data = TakeMessagePayload<PendingConnectionSecret>(hwnd, message, lParam);
            if (! data || ! data->secretOut || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult =
                PromptForConnectionSecretOnUiThread(data->connectionName.c_str(), data->kind, data->ownerWindow, data->secretOut, data->waitObserver);
            result = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostClearCachedConnectionSecret)
        {
            auto data = TakeMessagePayload<PendingClearConnectionSecretCache>(hwnd, message, lParam);
            if (! data || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult = ClearCachedConnectionSecretOnUiThread(data->connectionName.c_str(), data->kind);
            result                = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostUpgradeFtpAnonymousToPassword)
        {
            auto data = TakeMessagePayload<PendingUpgradeFtpAnonymousToPassword>(hwnd, message, lParam);
            if (! data || ! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            *data->dispatchResult = UpgradeFtpAnonymousToPasswordOnUiThread(data->connectionName.c_str(), data->ownerWindow, data->waitObserver);
            result                = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        if (message == WndMsg::kHostExecuteInPane)
        {
            auto data = TakeMessagePayload<PendingExecuteInPane>(hwnd, message, lParam);
            if (! data)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }

            const bool activateWindow = (data->flags & HOST_PANE_EXECUTE_FLAG_ACTIVATE_WINDOW) != 0;
            const HRESULT hr          = HostFolderWindow().ExecuteInActivePane(
                std::filesystem::path(data->folderPath), std::wstring_view(data->focusItemDisplayName), data->folderViewCommandId, activateWindow);

            result = static_cast<LRESULT>(hr);
            return true;
        }

        if (message == WndMsg::kHostOpenViewer)
        {
            auto data = TakeMessagePayload<PendingOpenViewer>(hwnd, message, lParam);
            if (! data)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }
            if (! data->dispatchResult)
            {
                result = static_cast<LRESULT>(E_POINTER);
                return true;
            }
            if (! data->fileSystem || data->pluginId.empty() || data->focusedPath.empty())
            {
                *data->dispatchResult = E_INVALIDARG;
                result                = static_cast<LRESULT>(E_INVALIDARG);
                return true;
            }

            ViewerOpenContext context{.sizeBytes = sizeof(ViewerOpenContext)};
            context.ownerWindow           = data->ownerWindow;
            context.fileSystem            = data->fileSystem.get();
            context.fileSystemName        = data->fileSystemName.empty() ? nullptr : data->fileSystemName.c_str();
            context.focusedPath           = data->focusedPath.c_str();
            context.selectionPaths        = data->selectionPointers.empty() ? nullptr : data->selectionPointers.data();
            context.selectionCount        = static_cast<unsigned long>(data->selectionPointers.size());
            context.otherFiles            = data->otherFilePointers.empty() ? nullptr : data->otherFilePointers.data();
            context.otherFileCount        = static_cast<unsigned long>(data->otherFilePointers.size());
            context.focusedOtherFileIndex = data->focusedOtherFileIndex;
            context.flags                 = static_cast<ViewerOpenFlags>(data->viewerFlags);

            const HRESULT hr      = HostFolderWindow().OpenViewerWithPlugin(data->pluginId, context);
            *data->dispatchResult = hr;
            result                = static_cast<LRESULT>(*data->dispatchResult);
            return true;
        }

        return false;
    }

private:
    struct SessionSecretEntry
    {
        bool present = false;
        std::wstring secret;
    };

    [[nodiscard]] static bool EqualsIgnoreCase(std::wstring_view a, std::wstring_view b) noexcept
    {
        if (a.size() != b.size())
        {
            return false;
        }

        for (size_t i = 0; i < a.size(); ++i)
        {
            if (std::towlower(a[i]) != std::towlower(b[i]))
            {
                return false;
            }
        }

        return true;
    }

    [[nodiscard]] static std::string Utf8FromUtf16(std::wstring_view text) noexcept
    {
        return Common::Strings::Utf8FromUtf16StrictOrEmpty(text);
    }

    [[nodiscard]] static const Common::Settings::ConnectionProfile* FindConnectionProfile(std::wstring_view connectionName) noexcept
    {
        if (connectionName.empty() || ! HostSettings().connections)
        {
            return nullptr;
        }

        const auto& items = HostSettings().connections->items;

        const auto byName = std::find_if(items.begin(), items.end(), [&](const Common::Settings::ConnectionProfile& c) noexcept {
            return ! c.name.empty() && EqualsIgnoreCase(c.name, connectionName);
        });
        if (byName != items.end())
        {
            return &(*byName);
        }

        return nullptr;
    }

    [[nodiscard]] static Common::Settings::ConnectionProfile* FindConnectionProfileMutable(std::wstring_view connectionName) noexcept
    {
        if (connectionName.empty() || ! HostSettings().connections)
        {
            return nullptr;
        }

        auto& items = HostSettings().connections->items;

        const auto byName = std::find_if(items.begin(), items.end(), [&](Common::Settings::ConnectionProfile& c) noexcept {
            return ! c.name.empty() && EqualsIgnoreCase(c.name, connectionName);
        });
        if (byName != items.end())
        {
            return &(*byName);
        }

        return nullptr;
    }

    [[nodiscard]] static const wchar_t* AuthModeToString(Common::Settings::ConnectionAuthMode mode) noexcept
    {
        switch (mode)
        {
            case Common::Settings::ConnectionAuthMode::Anonymous: return L"anonymous";
            case Common::Settings::ConnectionAuthMode::SshKey: return L"sshKey";
            case Common::Settings::ConnectionAuthMode::OAuth2Pkce: return L"oauth2Pkce";
            case Common::Settings::ConnectionAuthMode::Password:
            default: return L"password";
        }
    }

    [[nodiscard]] static const wchar_t* ConnectionSecretKindToString(HostConnectionSecretKind kind) noexcept
    {
        switch (kind)
        {
            case HOST_CONNECTION_SECRET_PASSWORD: return L"password";
            case HOST_CONNECTION_SECRET_SSH_KEY_PASSPHRASE: return L"sshKeyPassphrase";
            case HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN: return L"refreshToken";
        }
        return L"password";
    }

    [[nodiscard]] static RedSalamander::Connections::SecretKind ToLocalSecretKind(HostConnectionSecretKind kind) noexcept
    {
        switch (kind)
        {
            case HOST_CONNECTION_SECRET_SSH_KEY_PASSPHRASE: return RedSalamander::Connections::SecretKind::SshKeyPassphrase;
            case HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN: return RedSalamander::Connections::SecretKind::RefreshToken;
            case HOST_CONNECTION_SECRET_PASSWORD:
            default: return RedSalamander::Connections::SecretKind::Password;
        }
    }

    static void SecureClear(std::wstring& text) noexcept
    {
        if (! text.empty())
        {
            SecureZeroMemory(text.data(), text.size() * sizeof(wchar_t));
        }
        text.clear();
    }

    void clearAllSessionSecrets() noexcept
    {
        for (auto& [id, entry] : _sessionPasswordByConnectionId)
        {
            SecureClear(entry.secret);
        }
        _sessionPasswordByConnectionId.clear();

        for (auto& [id, entry] : _sessionPassphraseByConnectionId)
        {
            SecureClear(entry.secret);
        }
        _sessionPassphraseByConnectionId.clear();

        for (auto& [id, entry] : _sessionRefreshTokenByConnectionId)
        {
            SecureClear(entry.secret);
        }
        _sessionRefreshTokenByConnectionId.clear();
        RedSalamander::Connections::ClearAllSecretAccessAuthorizations();
    }

    HRESULT ShowConnectionManagerOnUiThread(const HostConnectionManagerRequest& request, HostConnectionManagerResult* result) noexcept
    {
        if (! result)
        {
            return E_POINTER;
        }

        const HWND hostWindow = GetInitializedHostWindow();
        if (! hostWindow || ! IsCurrentThreadWindowThread(hostWindow))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        HWND owner = request.ownerWindow;
        if (! owner || ! IsWindow(owner))
        {
            owner = GetAncestor(hostWindow, GA_ROOT);
        }
        else
        {
            owner = GetAncestor(owner, GA_ROOT);
        }
        if (! owner || ! IsWindow(owner))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        std::wstring selectedName;
        const std::wstring_view filter = (request.filterPluginId && request.filterPluginId[0] != L'\0') ? request.filterPluginId : L"";
        const HRESULT hr =
            ShowConnectionManagerDialog(owner, HostFolderWindow(), L"RedSalamander", HostSettings(), HostFolderWindow().GetTheme(), filter, selectedName);
        if (hr == S_FALSE)
        {
            return S_FALSE;
        }
        if (FAILED(hr))
        {
            return hr;
        }

        if (selectedName.empty())
        {
            return E_FAIL;
        }

        const size_t bytes = (selectedName.size() + 1u) * sizeof(wchar_t);
        wil::unique_cotaskmem_string mem(static_cast<wchar_t*>(CoTaskMemAlloc(bytes)));
        if (! mem)
        {
            return E_OUTOFMEMORY;
        }
        memcpy(mem.get(), selectedName.c_str(), bytes);
        result->connectionName = mem.release();
        return S_OK;
    }

    HRESULT BuildConnectionJsonUtf8(const wchar_t* connectionName, char** jsonUtf8) noexcept
    {
        if (! jsonUtf8)
        {
            return E_POINTER;
        }
        *jsonUtf8 = nullptr;

        const HRESULT hrHostReady = EnsureHostUiThreadReady();
        if (FAILED(hrHostReady))
        {
            return hrHostReady;
        }

        const Common::Settings::ConnectionProfile* profile = FindConnectionProfile(connectionName);
        if (! profile)
        {
            return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
        }

        if (IsAutomationModeFromCommandLine() && ConnectionProfileUtils::ConnectionProfileUsesInsecureTls(*profile))
        {
            const bool allowInAutomation = HostSettings().connections ? HostSettings().connections->allowInsecureTlsInAutomation : false;
            const bool acked             = ConnectionProfileUtils::ExtraGetBool(profile->extra, "insecureTlsAck").value_or(false);
            if (! allowInAutomation || ! acked)
            {
                Debug::Warning(L"Blocked insecure TLS connection in automation: connection='{}' pluginId='{}' allowInsecureTlsInAutomation={} acked={}",
                               profile->name,
                               profile->pluginId,
                               allowInAutomation ? 1 : 0,
                               acked ? 1 : 0);
                return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
            }
        }

        yyjson_mut_doc* doc = yyjson_mut_doc_new(nullptr);
        if (! doc)
        {
            return E_OUTOFMEMORY;
        }

        auto freeDoc         = wil::scope_exit([&] { yyjson_mut_doc_free(doc); });
        yyjson_mut_val* root = yyjson_mut_obj(doc);
        if (! root)
        {
            return E_OUTOFMEMORY;
        }
        yyjson_mut_doc_set_root(doc, root);

        auto addWideString = [&](const char* key, std::wstring_view value) -> HRESULT
        {
            const std::string utf8 = Utf8FromUtf16(value);
            if (utf8.empty() && ! value.empty())
            {
                return HRESULT_FROM_WIN32(ERROR_NO_UNICODE_TRANSLATION);
            }

            yyjson_mut_val* str = yyjson_mut_strncpy(doc, utf8.c_str(), utf8.size());
            if (! str)
            {
                return E_OUTOFMEMORY;
            }

            yyjson_mut_obj_add_val(doc, root, key, str);
            return S_OK;
        };

        HRESULT hr = addWideString("id", profile->id);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = addWideString("name", profile->name);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = addWideString("pluginId", profile->pluginId);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = addWideString("host", profile->host);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = addWideString("initialPath", profile->initialPath.empty() ? L"/" : profile->initialPath);
        if (FAILED(hr))
        {
            return hr;
        }
        hr = addWideString("userName", profile->userName);
        if (FAILED(hr))
        {
            return hr;
        }

        yyjson_mut_obj_add_uint(doc, root, "port", profile->port);
        yyjson_mut_obj_add_bool(doc, root, "savePassword", profile->savePassword);
        yyjson_mut_obj_add_bool(doc, root, "requireWindowsHello", profile->requireWindowsHello);

        const wchar_t* authModeWide = AuthModeToString(profile->authMode);
        if (authModeWide)
        {
            const std::string authModeUtf8 = Utf8FromUtf16(authModeWide);
            if (! authModeUtf8.empty())
            {
                yyjson_mut_obj_add_strcpy(doc, root, "authMode", authModeUtf8.c_str());
            }
        }

        if (const auto keyPath = Common::Settings::GetWString(profile->extra, "sshPrivateKey"); keyPath.has_value() && ! keyPath->empty())
        {
            static_cast<void>(addWideString("sshPrivateKey", *keyPath));
        }
        if (const auto knownHosts = Common::Settings::GetWString(profile->extra, "sshKnownHosts"); knownHosts.has_value() && ! knownHosts->empty())
        {
            static_cast<void>(addWideString("sshKnownHosts", *knownHosts));
        }
        if (profile->pluginId == L"builtin/file-system-imap")
        {
            if (const auto ignoreSslTrust = ConnectionProfileUtils::ExtraGetBool(profile->extra, "ignoreSslTrust"); ignoreSslTrust.has_value())
            {
                yyjson_mut_obj_add_bool(doc, root, "ignoreSslTrust", ignoreSslTrust.value());
            }
        }

        // Full plugin-specific extra payload (best-effort; intended for plugins and advanced settings).
        {
            std::string extraJson;
            if (SUCCEEDED(Common::Settings::SerializeJsonValue(profile->extra, extraJson)) && ! extraJson.empty())
            {
                yyjson_read_err extraErr{};
                yyjson_doc* extraDoc = yyjson_read_opts(extraJson.data(), extraJson.size(), YYJSON_READ_ALLOW_BOM, nullptr, &extraErr);
                if (extraDoc)
                {
                    auto freeExtraDoc = wil::scope_exit([&] { yyjson_doc_free(extraDoc); });
                    if (yyjson_val* extraRoot = yyjson_doc_get_root(extraDoc); extraRoot && yyjson_is_obj(extraRoot))
                    {
                        if (yyjson_mut_val* extraCopy = yyjson_val_mut_copy(doc, extraRoot))
                        {
                            yyjson_mut_obj_add_val(doc, root, "extra", extraCopy);
                        }
                    }
                }
            }
        }

        yyjson_write_err writeErr{};
        size_t jsonLen = 0;
        char* json     = yyjson_mut_write_opts(doc, YYJSON_WRITE_NOFLAG, nullptr, &jsonLen, &writeErr);
        if (! json)
        {
            return writeErr.code == YYJSON_WRITE_ERROR_MEMORY_ALLOCATION ? E_OUTOFMEMORY : E_FAIL;
        }

        auto freeJson = wil::scope_exit([&] { free(json); });

        wil::unique_cotaskmem_ptr<char> out(static_cast<char*>(CoTaskMemAlloc(jsonLen + 1u)));
        if (! out)
        {
            return E_OUTOFMEMORY;
        }

        memcpy(out.get(), json, jsonLen);
        out.get()[jsonLen] = '\0';
        *jsonUtf8          = out.release();
        return S_OK;
    }

    HRESULT GetConnectionSecretOnUiThread(
        const wchar_t* connectionName, HostConnectionSecretKind kind, HWND ownerWindow, wchar_t** secretOut, HostCredentialWaitObserver observer) noexcept
    {
        if (! secretOut)
        {
            return E_POINTER;
        }
        *secretOut = nullptr;

        HWND hostWindow           = nullptr;
        const HRESULT hrHostReady = EnsureHostUiThreadReady(hostWindow);
        if (FAILED(hrHostReady))
        {
            return hrHostReady;
        }

        const Common::Settings::ConnectionProfile* profile = FindConnectionProfile(connectionName);
        if (! profile)
        {
            Debug::Error(L"GetConnectionSecret failed: connection not found: '{}'", connectionName ? connectionName : L"(null)");
            return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
        }

        const wchar_t* kindText = ConnectionSecretKindToString(kind);
        auto* sessionMap        = &_sessionPasswordByConnectionId;
        if (kind == HOST_CONNECTION_SECRET_SSH_KEY_PASSPHRASE)
        {
            sessionMap = &_sessionPassphraseByConnectionId;
        }
        else if (kind == HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN)
        {
            sessionMap = &_sessionRefreshTokenByConnectionId;
        }

        // Session cache takes priority (allows ephemeral secrets even when not persisted).
        if (! profile->id.empty())
        {
            auto& map = *sessionMap;
            if (const auto it = map.find(profile->id); it != map.end())
            {
                if (! it->second.present)
                {
                    return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
                }
                const std::wstring_view cached = it->second.secret;
                const size_t bytes             = (cached.size() + 1u) * sizeof(wchar_t);
                wil::unique_cotaskmem_string mem(static_cast<wchar_t*>(CoTaskMemAlloc(bytes)));
                if (! mem)
                {
                    return E_OUTOFMEMORY;
                }

                if (! cached.empty())
                {
                    memcpy(mem.get(), cached.data(), cached.size() * sizeof(wchar_t));
                }
                mem.get()[cached.size()] = L'\0';
                *secretOut               = mem.release();
                return S_OK;
            }
        }

        HWND owner = ownerWindow;

        const Common::Settings::ConnectionsSettings defaults{};
        bool bypassWindowsHello                  = false;
        uint32_t windowsHelloReauthTimeoutMinute = defaults.windowsHelloReauthTimeoutMinute;
        if (HostSettings().connections)
        {
            bypassWindowsHello              = HostSettings().connections->bypassWindowsHello;
            windowsHelloReauthTimeoutMinute = HostSettings().connections->windowsHelloReauthTimeoutMinute;
        }

        const RedSalamander::Connections::SecretKind secretKind = ToLocalSecretKind(kind);

        const bool isQuickConnect = RedSalamander::Connections::IsQuickConnectConnectionId(profile->id);

        if (isQuickConnect)
        {
            std::wstring secret;
            const HRESULT loadHr = RedSalamander::Connections::LoadQuickConnectSecret(secretKind, secret);
            if (FAILED(loadHr))
            {
                Debug::Error(L"GetConnectionSecret failed: LoadQuickConnectSecret failed for connection '{}' (id={}) hr=0x{:08X}",
                             profile->name,
                             profile->id,
                             static_cast<unsigned long>(loadHr));
                return loadHr;
            }

            Debug::Info(
                L"GetConnectionSecret loaded connection='{}' id='{}' kind='{}' secretPresent={}", profile->name, profile->id, kindText, secret.empty() ? 0 : 1);

            const size_t bytes = (secret.size() + 1u) * sizeof(wchar_t);
            wil::unique_cotaskmem_string mem(static_cast<wchar_t*>(CoTaskMemAlloc(bytes)));
            if (! mem)
            {
                return E_OUTOFMEMORY;
            }

            memcpy(mem.get(), secret.c_str(), bytes);
            *secretOut = mem.release();
            return S_OK;
        }

        if (! profile->savePassword)
        {
            return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
        }

        Debug::Info(L"GetConnectionSecret request connection='{}' id='{}' kind='{}' requireHello={} bypassHello={} reauthTimeoutMinute={}",
                    profile->name,
                    profile->id,
                    kindText,
                    profile->requireWindowsHello ? 1 : 0,
                    bypassWindowsHello ? 1 : 0,
                    windowsHelloReauthTimeoutMinute);

        if (profile->requireWindowsHello && ! bypassWindowsHello)
        {
            const bool shouldPrompt = ! RedSalamander::Connections::IsSecretAccessAuthorized(
                profile->id, secretKind, RedSalamander::Connections::SecretAccessPurpose::Background, 0u);

            if (shouldPrompt)
            {
                if (! owner || ! IsWindow(owner))
                {
                    HWND fallbackWindow     = nullptr;
                    const HRESULT hostReady = EnsureHostUiThreadReady(fallbackWindow);
                    if (SUCCEEDED(hostReady))
                    {
                        hostWindow = fallbackWindow;
                        owner      = hostWindow;
                    }
                }

                const HRESULT helloHr = RunCredentialInteraction(observer, [&]() noexcept {
                    return RedSalamander::Security::VerifyWindowsHelloForWindow(owner, LoadStringResource(nullptr, IDS_CONNECTIONS_HELLO_PROMPT_CREDENTIAL));
                });
                if (FAILED(helloHr))
                {
                    Debug::Warning(L"GetConnectionSecret: Windows Hello verification failed for connection '{}' (id={}) hr=0x{:08X}",
                                   profile->name,
                                   profile->id,
                                   static_cast<unsigned long>(helloHr));
                    return helloHr;
                }

                if (! profile->id.empty())
                {
                    RedSalamander::Connections::NoteSecretAccessAuthorized(profile->id, secretKind);
                }
            }
        }

        std::wstring targetName;
        targetName = RedSalamander::Connections::BuildCredentialTargetName(profile->id, secretKind);

        std::wstring userName;
        std::wstring secret;
        const HRESULT loadHr = RedSalamander::Connections::LoadGenericCredential(targetName, userName, secret);
        if (FAILED(loadHr))
        {
            Debug::Error(L"GetConnectionSecret failed: LoadGenericCredential failed for connection '{}' (id={}) target='{}' hr=0x{:08X}",
                         profile->name,
                         profile->id,
                         targetName,
                         static_cast<unsigned long>(loadHr));
            return loadHr;
        }

        Debug::Info(
            L"GetConnectionSecret loaded connection='{}' id='{}' kind='{}' secretPresent={}", profile->name, profile->id, kindText, secret.empty() ? 0 : 1);

        const size_t bytes = (secret.size() + 1u) * sizeof(wchar_t);
        wil::unique_cotaskmem_string mem(static_cast<wchar_t*>(CoTaskMemAlloc(bytes)));
        if (! mem)
        {
            return E_OUTOFMEMORY;
        }

        memcpy(mem.get(), secret.c_str(), bytes);
        *secretOut = mem.release();
        return S_OK;
    }

    HRESULT PromptForConnectionSecretOnUiThread(
        const wchar_t* connectionName, HostConnectionSecretKind kind, HWND ownerWindow, wchar_t** secretOut, HostCredentialWaitObserver observer) noexcept;

    HRESULT SetConnectionSecretOnUiThread(const wchar_t* connectionName, HostConnectionSecretKind kind, const wchar_t* secret, BOOL persist) noexcept;

    HRESULT DeleteConnectionSecretOnUiThread(const wchar_t* connectionName, HostConnectionSecretKind kind, BOOL deletePersisted) noexcept;

    HRESULT ClearCachedConnectionSecretOnUiThread(const wchar_t* connectionName, HostConnectionSecretKind kind) noexcept;

    HRESULT UpgradeFtpAnonymousToPasswordOnUiThread(const wchar_t* connectionName, HWND ownerWindow, HostCredentialWaitObserver observer) noexcept;

    HRESULT ShowAlertOnUiThread(const HostAlertRequest& request, void* cookie) noexcept
    {
        const bool blocksInput = request.modality == HOST_ALERT_MODAL;
        const bool closable    = request.closable != FALSE;

        std::wstring title;
        if (request.title && request.title[0] != L'\0')
        {
            title = request.title;
        }

        std::wstring message;
        if (request.message)
        {
            message = request.message;
        }

        if (message.empty())
        {
            return E_INVALIDARG;
        }

        HWND hostWindow = nullptr;
        if (request.scope != HOST_ALERT_SCOPE_WINDOW)
        {
            const HRESULT hrHostReady = EnsureHostUiThreadReady(hostWindow);
            if (FAILED(hrHostReady))
            {
                return hrHostReady;
            }
        }

        const RedSalamander::Ui::AlertTheme theme = BuildHostAlertTheme();

        RedSalamander::Ui::AlertModel model{};
        model.severity = ToUiAlertSeverity(request.severity);
        model.title    = std::move(title);
        model.message  = std::move(message);
        model.closable = closable;

        if (request.scope == HOST_ALERT_SCOPE_APPLICATION)
        {
            if (! _applicationOverlay)
            {
                _applicationOverlay = std::make_unique<RedSalamander::Ui::AlertOverlayWindow>();
            }
            return _applicationOverlay->ShowForParentClient(hostWindow, theme, std::move(model), blocksInput);
        }

        if (request.scope == HOST_ALERT_SCOPE_WINDOW)
        {
            if (! request.targetWindow || ! IsWindow(request.targetWindow))
            {
                return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
            }

            auto& overlay = _windowOverlays[request.targetWindow];
            if (! overlay)
            {
                overlay = std::make_unique<RedSalamander::Ui::AlertOverlayWindow>();
                overlay->SetTrackedWindowDestroyedCallback(this, &HostServices::OnWindowAlertTargetDestroyed);
            }

            return overlay->ShowForAnchor(request.targetWindow, theme, std::move(model), blocksInput);
        }

        const FolderView::OverlaySeverity folderSeverity = ToFolderOverlaySeverity(request.severity);
        const FolderWindow::Pane pane                    = ResolvePaneScopeTarget(cookie);
        HostFolderWindow().ShowPaneAlertOverlay(
            pane, FolderView::ErrorOverlayKind::Operation, folderSeverity, std::move(model.title), std::move(model.message), S_OK, closable, blocksInput);
        return S_OK;
    }

    // The target window of a window-scope alert is being destroyed: drop its entry, so the map does
    // not grow and a recycled HWND value gets a fresh overlay. Runs last on the overlay's teardown
    // path; authority is removed from the map before the overlay is deleted.
    static void OnWindowAlertTargetDestroyed(void* context, RedSalamander::Ui::AlertOverlayWindow& overlay) noexcept
    {
        auto& overlays = static_cast<HostServices*>(context)->_windowOverlays;
        for (auto it = overlays.begin(); it != overlays.end(); ++it)
        {
            if (it->second.get() == &overlay)
            {
                auto owned = std::move(it->second);
                overlays.erase(it);
                return;
            }
        }
    }

    HRESULT ClearAlertOnUiThread(HostAlertScope scope, void* cookie) noexcept
    {
        if (scope == HOST_ALERT_SCOPE_APPLICATION)
        {
            if (_applicationOverlay)
            {
                _applicationOverlay->Hide();
            }
            return S_OK;
        }

        if (scope == HOST_ALERT_SCOPE_WINDOW)
        {
            HWND targetWindow = reinterpret_cast<HWND>(cookie);
            if (! targetWindow)
            {
                return E_INVALIDARG;
            }

            const auto it = _windowOverlays.find(targetWindow);
            if (it != _windowOverlays.end())
            {
                // Remove authority before Hide/Destroy can run synchronous
                // window callbacks. A recycled HWND cannot reuse this overlay.
                auto overlay = std::move(it->second);
                _windowOverlays.erase(it);
                if (overlay)
                    overlay->Hide();
            }
            return S_OK;
        }

        HWND hostWindow           = nullptr;
        const HRESULT hrHostReady = EnsureHostUiThreadReady(hostWindow);
        if (FAILED(hrHostReady))
        {
            return hrHostReady;
        }

        const FolderWindow::Pane pane = ResolvePaneScopeTarget(cookie);
        HostFolderWindow().DismissPaneAlertOverlay(pane);
        return S_OK;
    }

    HRESULT ShowPromptOnUiThread(const HostPromptRequest& request, void* cookie, HostPromptResult* result) noexcept
    {
        if (! result)
        {
            return E_POINTER;
        }

        HWND targetWindow = ResolvePromptTargetWindow(request, cookie);
        if (! targetWindow || ! IsWindow(targetWindow))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
        }

        std::wstring caption;
        if (request.title && request.title[0] != L'\0')
        {
            caption = request.title;
        }

        std::wstring text = request.message ? request.message : L"";
        if (text.empty())
        {
            return E_INVALIDARG;
        }

        HostPromptResult primaryResult = DefaultPromptResultForButtons(request.buttons);
        if (request.defaultResult != HOST_PROMPT_RESULT_NONE && PromptButtonsSupportResult(request.buttons, request.defaultResult))
        {
            primaryResult = request.defaultResult;
        }

        const HostPromptResult escapeResult = EscapePromptResultForButtons(request.buttons);

        RedSalamander::Ui::AlertModel model{};
        model.severity = ToUiAlertSeverity(request.severity);

        std::wstring operationLabel;
        switch (request.presentation)
        {
            case HOST_PROMPT_PRESENTATION_COPY:
                model.presentation = RedSalamander::Ui::AlertPresentation::Copy;
                operationLabel     = LoadStringResource(nullptr, IDS_FILEOP_OPERATION_COPY);
                break;
            case HOST_PROMPT_PRESENTATION_MOVE:
                model.presentation = RedSalamander::Ui::AlertPresentation::Move;
                operationLabel     = LoadStringResource(nullptr, IDS_FILEOP_OPERATION_MOVE);
                break;
            case HOST_PROMPT_PRESENTATION_MOVE_CONTINUE:
                model.presentation = RedSalamander::Ui::AlertPresentation::Move;
                operationLabel     = LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_BTN_CONTINUE);
                break;
            case HOST_PROMPT_PRESENTATION_DELETE:
                model.presentation = RedSalamander::Ui::AlertPresentation::Delete;
                operationLabel     = LoadStringResource(nullptr, IDS_FILEOP_OPERATION_DELETE);
                break;
            case HOST_PROMPT_PRESENTATION_RECYCLE:
                model.presentation = RedSalamander::Ui::AlertPresentation::Delete;
                operationLabel     = LoadStringResource(nullptr, IDS_CMD_MOVE_TO_RECYCLE_BIN);
                break;
            case HOST_PROMPT_PRESENTATION_ARTIFACT_TOUCH:
                model.presentation = RedSalamander::Ui::AlertPresentation::Severity;
                operationLabel     = LoadStringResource(nullptr, IDS_FILEOPS_CONSENT_BTN_CONTINUE);
                break;
            case HOST_PROMPT_PRESENTATION_ARTIFACT_BLOCKED: model.presentation = RedSalamander::Ui::AlertPresentation::Severity; break;
            case HOST_PROMPT_PRESENTATION_DEFAULT:
            default: model.presentation = RedSalamander::Ui::AlertPresentation::Severity; break;
        }

        if (caption.empty() && ! operationLabel.empty())
        {
            caption = operationLabel;
        }

        model.title    = std::move(caption);
        model.message  = std::move(text);
        model.closable = true;

        if (request.fileOperationOptions)
        {
            const HostFileOperationPromptOptions& options = *request.fileOperationOptions;
            auto addOption = [&model](uint32_t id, std::wstring label, std::vector<RedSalamander::Ui::AlertOptionChoice> choices, uint64_t selectedValue)
            {
                RedSalamander::Ui::AlertOption option{};
                option.id      = id;
                option.label   = std::move(label);
                option.choices = std::move(choices);
                for (size_t index = 0; index < option.choices.size(); ++index)
                {
                    if (option.choices[index].value == selectedValue)
                    {
                        option.selectedIndex = index;
                        break;
                    }
                }
                model.options.emplace_back(std::move(option));
            };

            if (request.presentation != HOST_PROMPT_PRESENTATION_MOVE)
            {
                // Preserve/Skip is a Copy option; a Move relocates every link object as stored.
                addOption(kPromptOptionLinks,
                          LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_LINKS),
                          {{HOST_FILE_OPERATION_LINK_PRESERVE, LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_LINKS_PRESERVE)},
                           {HOST_FILE_OPERATION_LINK_SKIP, LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_LINKS_SKIP)}},
                          options.linkPolicy);
            }
            std::wstring verifyLabel = LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_VERIFY);
            std::vector<RedSalamander::Ui::AlertOptionChoice> verifyChoices{
                {0u, LoadStringResource(nullptr, IDS_PREFS_COMMON_OFF)},
                {1u, LoadStringResource(nullptr, IDS_PREFS_COMMON_ON)},
            };
            uint64_t selectedVerify = options.verifyAfterCopy;
            if (options.verificationAvailability == HOST_FILE_OPERATION_VERIFICATION_UNSUPPORTED)
            {
                verifyLabel = LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_VERIFY_UNSUPPORTED);
                verifyChoices.resize(1u);
                selectedVerify = 0u;
            }
            else if (options.verificationAvailability == HOST_FILE_OPERATION_VERIFICATION_NOT_APPLICABLE)
            {
                verifyLabel = LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_VERIFY_NOT_APPLICABLE);
                verifyChoices.resize(1u);
                selectedVerify = 0u;
            }
            else if (options.verificationAvailability == HOST_FILE_OPERATION_VERIFICATION_CHECK_DURING_OPERATION)
            {
                verifyLabel = LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_VERIFY_RUNTIME_CHECK);
            }
            addOption(kPromptOptionVerify, std::move(verifyLabel), std::move(verifyChoices), selectedVerify);
            if (options.collisionPolicy != HOST_FILE_OPERATION_COLLISION_UNSPECIFIED)
            {
                addOption(kPromptOptionCollision,
                          LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_COLLISION),
                          {{HOST_FILE_OPERATION_COLLISION_ASK, LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_COLLISION_ASK)},
                           {HOST_FILE_OPERATION_COLLISION_SKIP, LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_LINKS_SKIP)},
                           {HOST_FILE_OPERATION_COLLISION_KEEP_BOTH, LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_BTN_KEEP_BOTH)},
                           {HOST_FILE_OPERATION_COLLISION_REPLACE_OLDER, LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_COLLISION_REPLACE_OLDER)}},
                          options.collisionPolicy);
            }
            addOption(kPromptOptionExecution,
                      LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_START),
                      {{HOST_FILE_OPERATION_EXECUTION_QUEUE, LoadStringResource(nullptr, IDS_FILEOPS_BTN_MODE_QUEUE)},
                       {HOST_FILE_OPERATION_EXECUTION_PARALLEL, LoadStringResource(nullptr, IDS_FILEOPS_BTN_MODE_PARALLEL)}},
                      options.executionMode);

            addOption(kPromptOptionBandwidth,
                      LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_BANDWIDTH),
                      BuildFileOperationBandwidthChoices(options.bandwidthLimitBytesPerSecond),
                      options.bandwidthLimitBytesPerSecond);

            RedSalamander::Ui::AlertButton editBandwidth{};
            editBandwidth.id    = kPromptEditBandwidth;
            editBandwidth.label = LoadStringResource(nullptr, IDS_FILEOP_SPEED_LIMIT_MENU_CUSTOM);
            editBandwidth.role  = RedSalamander::Ui::AlertButtonRole::Option;
            model.buttons.push_back(std::move(editBandwidth));

            if (options.clipboardMoveConsumesCutList != 0u)
            {
                model.message.append(L"\n\n");
                model.message.append(LoadStringResource(nullptr, IDS_FILEOPS_CONFIRM_CLIPBOARD_MOVE_WARNING));
            }
        }

        std::wstring labelOk     = LoadStringResource(nullptr, IDS_BTN_OK);
        std::wstring labelCancel = LoadStringResource(nullptr, IDS_BTN_CANCEL);
        std::wstring labelYes    = LoadStringResource(nullptr, IDS_BTN_YES);
        std::wstring labelNo     = LoadStringResource(nullptr, IDS_BTN_NO);
        if (request.presentation == HOST_PROMPT_PRESENTATION_ARTIFACT_BLOCKED)
        {
            // I35 R7.1/R7.2: Retry, Open location in File Explorer and Close; see HostPromptPresentation.
            std::wstring close        = LoadStringResource(nullptr, IDS_FILEOPS_BTN_CLOSE);
            std::wstring openLocation = LoadStringResource(nullptr, IDS_FILEOPS_ARTIFACT_ACTION_OPEN_LOCATION);
            labelYes                  = LoadStringResource(nullptr, IDS_FILEOPS_CONFLICT_BTN_RETRY);
            labelOk                   = request.buttons == HOST_PROMPT_BUTTONS_OK ? close : openLocation;
            labelNo                   = request.buttons == HOST_PROMPT_BUTTONS_YES_NO ? close : openLocation;
            labelCancel               = std::move(close);
        }

        auto addButton = [&](uint32_t id, const std::wstring& label, HostPromptResult thisResult) -> void
        {
            RedSalamander::Ui::AlertButton button{};
            button.id      = id;
            button.label   = label;
            button.primary = thisResult == primaryResult;
            button.role    = thisResult == HOST_PROMPT_RESULT_CANCEL ? RedSalamander::Ui::AlertButtonRole::Cancel
                             : thisResult == HOST_PROMPT_RESULT_OK   ? RedSalamander::Ui::AlertButtonRole::Accept
                                                                     : RedSalamander::Ui::AlertButtonRole::Option;
            model.buttons.push_back(std::move(button));
        };

        switch (request.buttons)
        {
            case HOST_PROMPT_BUTTONS_OK:
                addButton(static_cast<uint32_t>(IDOK), operationLabel.empty() ? labelOk : operationLabel, HOST_PROMPT_RESULT_OK);
                break;
            case HOST_PROMPT_BUTTONS_OK_CANCEL:
                addButton(static_cast<uint32_t>(IDOK), operationLabel.empty() ? labelOk : operationLabel, HOST_PROMPT_RESULT_OK);
                addButton(static_cast<uint32_t>(IDCANCEL), labelCancel, HOST_PROMPT_RESULT_CANCEL);
                break;
            case HOST_PROMPT_BUTTONS_YES_NO:
                addButton(static_cast<uint32_t>(IDYES), labelYes, HOST_PROMPT_RESULT_YES);
                addButton(static_cast<uint32_t>(IDNO), labelNo, HOST_PROMPT_RESULT_NO);
                break;
            case HOST_PROMPT_BUTTONS_YES_NO_CANCEL:
                addButton(static_cast<uint32_t>(IDYES), labelYes, HOST_PROMPT_RESULT_YES);
                addButton(static_cast<uint32_t>(IDNO), labelNo, HOST_PROMPT_RESULT_NO);
                addButton(static_cast<uint32_t>(IDCANCEL), labelCancel, HOST_PROMPT_RESULT_CANCEL);
                break;
            default: addButton(static_cast<uint32_t>(IDOK), labelOk, HOST_PROMPT_RESULT_OK); break;
        }

        struct PromptState
        {
            HostPromptResult chosen                        = HOST_PROMPT_RESULT_NONE;
            bool completed                                 = false;
            bool editBandwidthRequested                    = false;
            bool editingBandwidth                          = false;
            RedSalamander::Ui::AlertOverlayWindow* overlay = nullptr;
        };

        PromptState state{};
        state.chosen = escapeResult;

        auto onPromptButton = [](void* context, uint32_t buttonId) noexcept
        {
            auto* self = static_cast<PromptState*>(context);
            if (! self || self->editingBandwidth)
            {
                return;
            }
            if (buttonId == kPromptEditBandwidth)
            {
                self->editBandwidthRequested = true;
                return;
            }

            self->chosen    = static_cast<HostPromptResult>(buttonId);
            self->completed = true;

            if (self->overlay)
            {
                self->overlay->Hide();
            }
        };

        RedSalamander::Ui::AlertOverlayWindow overlayWindow{};
        state.overlay = &overlayWindow;

        RedSalamander::Ui::AlertOverlayWindowCallbacks callbacks{};
        callbacks.context  = &state;
        callbacks.onButton = onPromptButton;
        overlayWindow.SetCallbacks(callbacks);
        overlayWindow.SetKeyBindings(static_cast<uint32_t>(primaryResult), static_cast<uint32_t>(escapeResult));

        const RedSalamander::Ui::AlertTheme theme = BuildHostAlertTheme();

        HRESULT hrShow = S_OK;
        if (request.scope == HOST_ALERT_SCOPE_APPLICATION)
        {
            HWND hostWindow           = nullptr;
            const HRESULT hrHostReady = EnsureHostUiThreadReady(hostWindow);
            if (FAILED(hrHostReady))
            {
                return hrHostReady;
            }

            hrShow = overlayWindow.ShowForParentClient(hostWindow, theme, std::move(model), true);
        }
        else
        {
            hrShow = overlayWindow.ShowForAnchor(targetWindow, theme, std::move(model), true);
        }

        if (FAILED(hrShow))
        {
            return hrShow;
        }

        g_hostBlockingPromptDepth.fetch_add(1u, std::memory_order_acq_rel);
        const auto endBlockingPrompt = wil::scope_exit([]() noexcept { g_hostBlockingPromptDepth.fetch_sub(1u, std::memory_order_acq_rel); });
        while (! state.completed && overlayWindow.IsVisible() && ! g_hostPromptShutdown.load(std::memory_order_acquire))
        {
            MSG msg{};
            bool sawMessage = false;
            while (PeekMessageW(&msg, nullptr, 0, 0, PM_REMOVE) != 0)
            {
                sawMessage = true;
                if (msg.message == WM_QUIT)
                {
                    PostQuitMessage(static_cast<int>(msg.wParam));
                    state.completed = true;
                    break;
                }

                TranslateMessage(&msg);
                DispatchMessageW(&msg);
                // A dispatched shutdown/close message can hide this prompt and queue owner teardown.
                // Return to the prompt caller before draining another queued message so the caller's
                // stack and any state it owns remain alive through that teardown boundary.
                if (state.completed || ! overlayWindow.IsVisible() || g_hostPromptShutdown.load(std::memory_order_acquire))
                {
                    state.completed = true;
                    break;
                }
                if (state.editBandwidthRequested)
                    break;
            }

            if (state.completed)
            {
                break;
            }

            if (! overlayWindow.IsVisible() || g_hostPromptShutdown.load(std::memory_order_acquire))
            {
                break;
            }

            if (std::exchange(state.editBandwidthRequested, false))
            {
                // Open outside the overlay callback so the action dispatch has unwound before the nested prompt runs.
                const uint64_t currentLimit = overlayWindow.GetOptionValue(kPromptOptionBandwidth).value_or(0u);
                state.editingBandwidth      = true;
                const auto limit            = FileOperations::ShowCustomSpeedLimitPrompt(overlayWindow.GetHwnd(), HostFolderWindow().GetTheme(), currentLimit);
                state.editingBandwidth      = false;
                if (limit && overlayWindow.IsVisible() && ! g_hostPromptShutdown.load(std::memory_order_acquire))
                {
                    const uint64_t acceptedLimit = limit.value();
                    overlayWindow.SetOptionChoices(kPromptOptionBandwidth, BuildFileOperationBandwidthChoices(acceptedLimit), acceptedLimit);
                }
                continue;
            }

            if (! sawMessage)
            {
                WaitMessage();
            }
        }

        if (request.fileOperationOptions && (state.chosen == HOST_PROMPT_RESULT_OK || state.chosen == HOST_PROMPT_RESULT_YES))
        {
            HostFileOperationPromptOptions accepted = *request.fileOperationOptions;
            if (const auto value = overlayWindow.GetOptionValue(kPromptOptionLinks); value.has_value())
            {
                accepted.linkPolicy = static_cast<HostFileOperationLinkPolicy>(value.value());
            }
            if (const auto value = overlayWindow.GetOptionValue(kPromptOptionVerify); value.has_value())
            {
                accepted.verifyAfterCopy = value.value() != 0u ? 1u : 0u;
            }
            if (const auto value = overlayWindow.GetOptionValue(kPromptOptionCollision); value.has_value())
            {
                accepted.collisionPolicy = static_cast<HostFileOperationCollisionPolicy>(value.value());
            }
            if (const auto value = overlayWindow.GetOptionValue(kPromptOptionExecution); value.has_value())
            {
                accepted.executionMode = static_cast<HostFileOperationExecutionMode>(value.value());
            }
            if (const auto value = overlayWindow.GetOptionValue(kPromptOptionBandwidth); value.has_value())
            {
                accepted.bandwidthLimitBytesPerSecond = value.value();
            }
            *request.fileOperationOptions = accepted;
        }

        *result = state.chosen;
        return S_OK;
    }

    std::atomic<ULONG> _refCount;
    std::unique_ptr<RedSalamander::Ui::AlertOverlayWindow> _applicationOverlay;
    std::unordered_map<HWND, std::unique_ptr<RedSalamander::Ui::AlertOverlayWindow>> _windowOverlays;
    std::unordered_map<std::wstring, SessionSecretEntry> _sessionPasswordByConnectionId;
    std::unordered_map<std::wstring, SessionSecretEntry> _sessionPassphraseByConnectionId;
    std::unordered_map<std::wstring, SessionSecretEntry> _sessionRefreshTokenByConnectionId;
};

HRESULT
HostServices::PromptForConnectionSecretOnUiThread(
    const wchar_t* connectionName, HostConnectionSecretKind kind, HWND ownerWindow, wchar_t** secretOut, HostCredentialWaitObserver observer) noexcept
{
    if (! secretOut)
    {
        return E_POINTER;
    }
    *secretOut = nullptr;

    HWND hostWindow           = nullptr;
    const HRESULT hrHostReady = EnsureHostUiThreadReady(hostWindow);
    if (FAILED(hrHostReady))
    {
        return hrHostReady;
    }

    Common::Settings::ConnectionProfile* profile = FindConnectionProfileMutable(connectionName);
    if (! profile)
    {
        Debug::Error(L"PromptForConnectionSecret failed: connection not found: '{}'", connectionName ? connectionName : L"(null)");
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    HWND owner = ownerWindow;
    if (! owner || ! IsWindow(owner))
    {
        owner = hostWindow;
    }

    const AppTheme& theme = HostFolderWindow().GetTheme();

    if (kind == HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const bool passphrase = (kind == HOST_CONNECTION_SECRET_SSH_KEY_PASSPHRASE);
    const UINT captionId  = passphrase ? IDS_CONNECTIONS_PROMPT_PASSPHRASE_CAPTION : IDS_CONNECTIONS_PROMPT_PASSWORD_CAPTION;
    const UINT messageId  = passphrase ? IDS_CONNECTIONS_PROMPT_PASSPHRASE_MESSAGE_FMT : IDS_CONNECTIONS_PROMPT_PASSWORD_MESSAGE_FMT;
    const UINT labelId    = passphrase ? IDS_CONNECTIONS_LABEL_PASSPHRASE : IDS_CONNECTIONS_LABEL_PASSWORD;

    const std::wstring caption = LoadStringResource(nullptr, captionId);
    std::wstring quickConnectLabel;
    std::wstring_view displayName = profile->name.empty() ? std::wstring_view(L"(unnamed)") : std::wstring_view(profile->name);
    if (RedSalamander::Connections::IsQuickConnectConnectionId(profile->id))
    {
        quickConnectLabel = LoadStringResource(nullptr, IDS_CONNECTIONS_QUICK_CONNECT);
        if (quickConnectLabel.empty())
        {
            quickConnectLabel = L"<Quick Connect>";
        }
        displayName = quickConnectLabel;
    }

    std::wstring message           = FormatStringResource(nullptr, messageId, displayName);
    const std::wstring secretLabel = LoadStringResource(nullptr, labelId);

    if (const std::wstring url = ConnectionProfileUtils::BuildConnectionDisplayUrl(*profile); ! url.empty())
    {
        message = std::format(L"{}\n{}", message, url);
    }

    const bool promptForUserAndPassword = ! passphrase && profile->authMode == Common::Settings::ConnectionAuthMode::Password && profile->userName.empty();

    std::wstring userName;
    std::wstring secret;
    auto clearSecret       = wil::scope_exit([&] { SecureClear(secret); });
    const HRESULT promptHr = RunCredentialInteraction(observer,
                                                      [&]() noexcept
    {
        return promptForUserAndPassword ? ::PromptForConnectionUserAndPassword(owner, theme, caption, message, {}, userName, secret)
                                        : ::PromptForConnectionSecret(owner, theme, caption, message, secretLabel, passphrase, secret);
    });
    if (FAILED(promptHr) || promptHr == S_FALSE)
    {
        return promptHr;
    }

    if (promptForUserAndPassword && ! userName.empty())
    {
        profile->userName = userName;

        if (RedSalamander::Connections::IsQuickConnectConnectionId(profile->id))
        {
            RedSalamander::Connections::SetQuickConnectProfile(*profile);
        }
        else
        {
            const HRESULT saveHr = SettingsHotReload::SaveSettingsAndSchema(L"RedSalamander", HostSettings());
            if (FAILED(saveHr))
            {
                const std::filesystem::path settingsPath = Common::Settings::GetSettingsPath(L"RedSalamander");
                Debug::Warning(
                    L"PromptForConnectionSecret: SaveSettings failed (hr=0x{:08X}) path={}", static_cast<unsigned long>(saveHr), settingsPath.wstring());
            }
        }
    }

    if (! profile->id.empty())
    {
        auto& map                 = passphrase ? _sessionPassphraseByConnectionId : _sessionPasswordByConnectionId;
        SessionSecretEntry& entry = map[profile->id];
        if (entry.present)
        {
            SecureClear(entry.secret);
        }
        entry.present = true;
        entry.secret.assign(secret);
        RedSalamander::Connections::NoteSecretAccessAuthorized(profile->id, ToLocalSecretKind(kind));
    }

    const size_t bytes = (secret.size() + 1u) * sizeof(wchar_t);
    wil::unique_cotaskmem_string mem(static_cast<wchar_t*>(CoTaskMemAlloc(bytes)));
    if (! mem)
    {
        return E_OUTOFMEMORY;
    }

    if (! secret.empty())
    {
        memcpy(mem.get(), secret.data(), secret.size() * sizeof(wchar_t));
    }
    mem.get()[secret.size()] = L'\0';
    *secretOut               = mem.release();
    return S_OK;
}

HRESULT HostServices::SetConnectionSecretOnUiThread(const wchar_t* connectionName, HostConnectionSecretKind kind, const wchar_t* secret, BOOL persist) noexcept
{
    const HRESULT hrHostReady = EnsureHostUiThreadReady();
    if (FAILED(hrHostReady))
    {
        return hrHostReady;
    }

    if (! secret)
    {
        return E_INVALIDARG;
    }

    const Common::Settings::ConnectionProfile* profile = FindConnectionProfile(connectionName);
    if (! profile)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    if (profile->id.empty())
    {
        return E_INVALIDARG;
    }

    auto* sessionMap = &_sessionPasswordByConnectionId;
    if (kind == HOST_CONNECTION_SECRET_SSH_KEY_PASSPHRASE)
    {
        sessionMap = &_sessionPassphraseByConnectionId;
    }
    else if (kind == HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN)
    {
        sessionMap = &_sessionRefreshTokenByConnectionId;
    }

    const std::wstring_view secretView(secret);
    const RedSalamander::Connections::SecretKind secretKind = ToLocalSecretKind(kind);
    if (RedSalamander::Connections::IsQuickConnectConnectionId(profile->id))
    {
        if (persist != FALSE || ! secretView.empty())
        {
            RedSalamander::Connections::SetQuickConnectSecret(secretKind, secretView);
        }
        else
        {
            RedSalamander::Connections::ClearQuickConnectSecret(secretKind);
        }

        SessionSecretEntry& entry = (*sessionMap)[profile->id];
        if (entry.present)
        {
            SecureClear(entry.secret);
        }
        entry.present = false;
        if (secretView.empty())
        {
            RedSalamander::Connections::ClearSecretAccessAuthorization(profile->id, secretKind);
        }
        else
        {
            entry.present = true;
            entry.secret.assign(secretView);
            RedSalamander::Connections::NoteSecretAccessAuthorized(profile->id, secretKind);
        }
        return S_OK;
    }

    SessionSecretEntry& entry = (*sessionMap)[profile->id];
    if (entry.present)
    {
        SecureClear(entry.secret);
    }
    entry.present = false;
    if (secretView.empty())
    {
        RedSalamander::Connections::ClearSecretAccessAuthorization(profile->id, secretKind);
    }
    else
    {
        entry.present = true;
        entry.secret.assign(secretView);
        RedSalamander::Connections::NoteSecretAccessAuthorized(profile->id, secretKind);
    }

    if (persist != FALSE)
    {
        const std::wstring targetName = RedSalamander::Connections::BuildCredentialTargetName(profile->id, secretKind);
        if (targetName.empty())
        {
            Debug::Error(L"HostServices: failed to build the credential target for connection '{}'.", profile->id);
            return E_FAIL;
        }

        if (secretView.empty())
        {
            const HRESULT deleteHr = RedSalamander::Connections::DeleteGenericCredential(targetName);
            if (FAILED(deleteHr) && deleteHr != HRESULT_FROM_WIN32(ERROR_NOT_FOUND))
            {
                Debug::Error(L"HostServices: failed to delete the persisted credential for connection '{}' (hr=0x{:08X}).",
                             profile->id,
                             static_cast<unsigned long>(deleteHr));
                return deleteHr;
            }
        }
        else
        {
            const HRESULT saveHr = RedSalamander::Connections::SaveGenericCredential(targetName, profile->userName, secretView);
            if (FAILED(saveHr))
            {
                Debug::Error(L"HostServices: failed to save the persisted credential for connection '{}' (hr=0x{:08X}).",
                             profile->id,
                             static_cast<unsigned long>(saveHr));
                return saveHr;
            }
        }
    }

    return S_OK;
}

HRESULT HostServices::DeleteConnectionSecretOnUiThread(const wchar_t* connectionName, HostConnectionSecretKind kind, BOOL deletePersisted) noexcept
{
    const HRESULT hrHostReady = EnsureHostUiThreadReady();
    if (FAILED(hrHostReady))
    {
        return hrHostReady;
    }

    if (deletePersisted == FALSE)
    {
        const HRESULT clearHr = ClearCachedConnectionSecretOnUiThread(connectionName, kind);
        return clearHr == HRESULT_FROM_WIN32(ERROR_NOT_FOUND) ? S_OK : clearHr;
    }

    const Common::Settings::ConnectionProfile* profile = FindConnectionProfile(connectionName);
    if (! profile)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    if (profile->id.empty())
    {
        return E_INVALIDARG;
    }

    const RedSalamander::Connections::SecretKind secretKind = ToLocalSecretKind(kind);
    if (RedSalamander::Connections::IsQuickConnectConnectionId(profile->id))
    {
        RedSalamander::Connections::ClearQuickConnectSecret(secretKind);
        const HRESULT clearHr = ClearCachedConnectionSecretOnUiThread(connectionName, kind);
        return clearHr == HRESULT_FROM_WIN32(ERROR_NOT_FOUND) ? S_OK : clearHr;
    }

    return SetConnectionSecretOnUiThread(connectionName, kind, L"", TRUE);
}

HRESULT HostServices::ClearCachedConnectionSecretOnUiThread(const wchar_t* connectionName, HostConnectionSecretKind kind) noexcept
{
    const HRESULT hrHostReady = EnsureHostUiThreadReady();
    if (FAILED(hrHostReady))
    {
        return hrHostReady;
    }

    const Common::Settings::ConnectionProfile* profile = FindConnectionProfile(connectionName);
    if (! profile)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    if (profile->id.empty())
    {
        return S_OK;
    }

    auto* sessionMap = &_sessionPasswordByConnectionId;
    if (kind == HOST_CONNECTION_SECRET_SSH_KEY_PASSPHRASE)
    {
        sessionMap = &_sessionPassphraseByConnectionId;
    }
    else if (kind == HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN)
    {
        sessionMap = &_sessionRefreshTokenByConnectionId;
    }
    auto& map = *sessionMap;

    const auto it = map.find(profile->id);
    if (it != map.end())
    {
        SecureClear(it->second.secret);
        map.erase(it);
    }

    RedSalamander::Connections::ClearSecretAccessAuthorization(profile->id, ToLocalSecretKind(kind));

    if (RedSalamander::Connections::IsQuickConnectConnectionId(profile->id))
    {
        RedSalamander::Connections::ClearQuickConnectSecret(ToLocalSecretKind(kind));
    }

    return S_OK;
}

HRESULT HostServices::UpgradeFtpAnonymousToPasswordOnUiThread(const wchar_t* connectionName, HWND ownerWindow, HostCredentialWaitObserver observer) noexcept
{
    HWND hostWindow           = nullptr;
    const HRESULT hrHostReady = EnsureHostUiThreadReady(hostWindow);
    if (FAILED(hrHostReady))
    {
        return hrHostReady;
    }

    Common::Settings::ConnectionProfile* profile = FindConnectionProfileMutable(connectionName);
    if (! profile)
    {
        Debug::Error(L"UpgradeFtpAnonymousToPassword failed: connection not found: '{}'", connectionName ? connectionName : L"(null)");
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    if (profile->pluginId != L"builtin/file-system-ftp")
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    if (profile->authMode != Common::Settings::ConnectionAuthMode::Anonymous)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
    }

    HWND owner = ownerWindow;
    if (! owner || ! IsWindow(owner))
    {
        owner = hostWindow;
    }

    const AppTheme& theme = HostFolderWindow().GetTheme();

    const std::wstring caption = LoadStringResource(nullptr, IDS_CONNECTIONS_PROMPT_FTP_CREDENTIALS_CAPTION);
    std::wstring message =
        FormatStringResource(nullptr, IDS_CONNECTIONS_PROMPT_FTP_ANON_REJECTED_MESSAGE_FMT, profile->name.empty() ? L"(unnamed)" : profile->name);

    if (const std::wstring url = ConnectionProfileUtils::BuildConnectionDisplayUrl(*profile); ! url.empty())
    {
        message = std::format(L"{}\n{}", message, url);
    }

    std::wstring userName;
    std::wstring password;

    const std::wstring initialUser = (! profile->userName.empty() && profile->userName != L"anonymous") ? profile->userName : L"";
    const HRESULT promptHr         = RunCredentialInteraction(
        observer, [&]() noexcept { return ::PromptForConnectionUserAndPassword(owner, theme, caption, message, initialUser, userName, password); });
    if (FAILED(promptHr) || promptHr == S_FALSE)
    {
        SecureClear(password);
        return promptHr;
    }

    profile->authMode = Common::Settings::ConnectionAuthMode::Password;
    profile->userName = userName;

    const HRESULT saveHr = SettingsHotReload::SaveSettingsAndSchema(L"RedSalamander", HostSettings());
    if (FAILED(saveHr))
    {
        const std::filesystem::path settingsPath = Common::Settings::GetSettingsPath(L"RedSalamander");
        Debug::Error(L"UpgradeFtpAnonymousToPassword: SaveSettings failed (hr=0x{:08X}) path={}", static_cast<unsigned long>(saveHr), settingsPath.wstring());
        SecureClear(password);
        return saveHr;
    }

    if (! profile->id.empty())
    {
        SessionSecretEntry& entry = _sessionPasswordByConnectionId[profile->id];
        if (entry.present)
        {
            SecureClear(entry.secret);
        }
        entry.present = true;
        entry.secret.assign(password);
        RedSalamander::Connections::NoteSecretAccessAuthorized(profile->id, RedSalamander::Connections::SecretKind::Password);
    }

    SecureClear(password);
    return S_OK;
}

HostServices& GetHostServicesImpl() noexcept
{
    static HostServices instance;
    return instance;
}

void ConfigureHostServices(FolderWindow& folderWindow, std::atomic<HWND>& folderWindowHwnd, Common::Settings::Settings& settings) noexcept
{
    g_hostFolderWindow.store(&folderWindow, std::memory_order_release);
    g_hostFolderWindowHwnd.store(&folderWindowHwnd, std::memory_order_release);
    g_hostSettings.store(&settings, std::memory_order_release);
}

IHost* GetHostServices() noexcept
{
    return &GetHostServicesImpl();
}

void HostClearConnectionSessionState() noexcept
{
    GetHostServicesImpl().ClearConnectionSessionState();
}
#ifdef ENABLE_TESTS
size_t HostGetTestWindowAlertOverlayCount() noexcept
{
    return GetHostServicesImpl().DebugWindowAlertOverlayCount();
}
#endif

void HostBeginPromptShutdown() noexcept
{
    g_hostPromptShutdown.store(true, std::memory_order_release);
}

void HostResetPromptShutdown() noexcept
{
    g_hostPromptShutdown.store(false, std::memory_order_release);
}

void ShutdownHostServicesUi() noexcept
{
    GetHostServicesImpl().ShutdownUiOverlays();
}

bool HostIsPromptShutdown() noexcept
{
    return g_hostPromptShutdown.load(std::memory_order_acquire);
}

bool HostIsBlockingPromptActive() noexcept
{
    return g_hostBlockingPromptDepth.load(std::memory_order_acquire) != 0u;
}

HRESULT HostShowAlert(const HostAlertRequest& request, void* cookie) noexcept
{
    wil::com_ptr_nothrow<IHostAlerts> alerts;
    const HRESULT hrQuery = GetHostServices()->QueryInterface(__uuidof(IHostAlerts), alerts.put_void());
    if (FAILED(hrQuery) || ! alerts)
    {
        return FAILED(hrQuery) ? hrQuery : E_NOINTERFACE;
    }

    return alerts->ShowAlert(&request, cookie);
}

HRESULT HostClearAlert(HostAlertScope scope, void* cookie) noexcept
{
    wil::com_ptr_nothrow<IHostAlerts> alerts;
    const HRESULT hrQuery = GetHostServices()->QueryInterface(__uuidof(IHostAlerts), alerts.put_void());
    if (FAILED(hrQuery) || ! alerts)
    {
        return FAILED(hrQuery) ? hrQuery : E_NOINTERFACE;
    }

    return alerts->ClearAlert(scope, cookie);
}

#ifdef ENABLE_TESTS
namespace
{
std::atomic<int> g_testPromptResultOverride{static_cast<int>(HOST_PROMPT_RESULT_NONE)};
std::atomic<uint64_t> g_testPromptRequestCount{0u};
std::mutex g_testPromptSnapshotMutex;
HostPromptDebugSnapshot g_testPromptSnapshot{};
bool g_hasTestPromptSnapshot = false;
std::deque<HostPromptResult> g_testPromptResultQueue;
std::optional<HostFileOperationPromptOptions> g_testPromptFileOperationOptionsOverride;
} // namespace
#endif

HRESULT HostShowPrompt(const HostPromptRequest& request, void* cookie, HostPromptResult* result) noexcept
{
    if (! result)
    {
        return E_POINTER;
    }
    if (g_hostPromptShutdown.load(std::memory_order_acquire))
    {
        *result = EscapePromptResultForButtons(request.buttons);
        return HRESULT_FROM_WIN32(ERROR_SHUTDOWN_IN_PROGRESS);
    }

#ifdef ENABLE_TESTS
    const auto applyFileOperationOptionsOverride = [&request]() noexcept
    {
        if (! request.fileOperationOptions)
        {
            return;
        }
        std::scoped_lock lock(g_testPromptSnapshotMutex);
        if (g_testPromptFileOperationOptionsOverride.has_value())
        {
            *request.fileOperationOptions = g_testPromptFileOperationOptionsOverride.value();
        }
    };
    {
        std::scoped_lock lock(g_testPromptSnapshotMutex);
        g_testPromptSnapshot.scope                   = request.scope;
        g_testPromptSnapshot.targetWindow            = request.targetWindow;
        g_testPromptSnapshot.severity                = request.severity;
        g_testPromptSnapshot.buttons                 = request.buttons;
        g_testPromptSnapshot.defaultResult           = request.defaultResult;
        g_testPromptSnapshot.presentation            = request.presentation;
        g_testPromptSnapshot.title                   = request.title ? request.title : L"";
        g_testPromptSnapshot.message                 = request.message ? request.message : L"";
        g_testPromptSnapshot.hasFileOperationOptions = request.fileOperationOptions != nullptr;
        g_testPromptSnapshot.fileOperationOptions    = request.fileOperationOptions ? *request.fileOperationOptions : HostFileOperationPromptOptions{};
        g_hasTestPromptSnapshot                      = true;
    }
    g_testPromptRequestCount.fetch_add(1u, std::memory_order_acq_rel);
    {
        // Queued answers are consumed one per prompt before the sticky override (multi-step flows
        // such as Retry followed by Close).
        std::scoped_lock lock(g_testPromptSnapshotMutex);
        if (! g_testPromptResultQueue.empty())
        {
            const HostPromptResult queued = g_testPromptResultQueue.front();
            g_testPromptResultQueue.pop_front();
            if (PromptButtonsSupportResult(request.buttons, queued))
            {
                *result = queued;
                return S_OK;
            }
        }
    }
    const auto testPromptResultOverride = static_cast<HostPromptResult>(g_testPromptResultOverride.load(std::memory_order_acquire));
    if (testPromptResultOverride != HOST_PROMPT_RESULT_NONE && PromptButtonsSupportResult(request.buttons, testPromptResultOverride))
    {
        *result = testPromptResultOverride;
        if (*result == HOST_PROMPT_RESULT_OK || *result == HOST_PROMPT_RESULT_YES)
        {
            applyFileOperationOptionsOverride();
        }
        return S_OK;
    }

    if (HostGetAutoAcceptPrompts())
    {
        // A blocked artifact touch has no affirmative action: Retry could loop and Open location
        // would launch File Explorer without a user. Automation closes it (I35 R7.1).
        if (request.presentation == HOST_PROMPT_PRESENTATION_ARTIFACT_BLOCKED)
        {
            *result = EscapePromptResultForButtons(request.buttons);
            return S_OK;
        }
        const HostPromptResult accept = DefaultPromptResultForButtons(request.buttons);
        *result                       = PromptButtonsSupportResult(request.buttons, accept) ? accept : request.defaultResult;
        if (*result == HOST_PROMPT_RESULT_NONE)
        {
            *result = accept;
        }
        if (*result == HOST_PROMPT_RESULT_OK || *result == HOST_PROMPT_RESULT_YES)
        {
            applyFileOperationOptionsOverride();
        }
        return S_OK;
    }
#endif

    wil::com_ptr_nothrow<IHostPrompts> prompts;
    const HRESULT hrQuery = GetHostServices()->QueryInterface(__uuidof(IHostPrompts), prompts.put_void());
    if (FAILED(hrQuery) || ! prompts)
    {
        return FAILED(hrQuery) ? hrQuery : E_NOINTERFACE;
    }

    return prompts->ShowPrompt(&request, cookie, result);
}

namespace
{
std::atomic<bool> g_autoAcceptPrompts{false};
} // namespace

void HostSetAutoAcceptPrompts(bool enabled) noexcept
{
    g_autoAcceptPrompts.store(enabled, std::memory_order_release);
}

bool HostGetAutoAcceptPrompts() noexcept
{
    return g_autoAcceptPrompts.load(std::memory_order_acquire);
}

#ifdef ENABLE_TESTS
void HostSetTestPromptResultOverride(HostPromptResult result) noexcept
{
    g_testPromptResultOverride.store(static_cast<int>(result), std::memory_order_release);
}

HostPromptResult HostGetTestPromptResultOverride() noexcept
{
    return static_cast<HostPromptResult>(g_testPromptResultOverride.load(std::memory_order_acquire));
}

void HostClearTestPromptResultOverride() noexcept
{
    g_testPromptResultOverride.store(static_cast<int>(HOST_PROMPT_RESULT_NONE), std::memory_order_release);
}

void HostSetTestPromptFileOperationOptionsOverride(const HostFileOperationPromptOptions& options) noexcept
{
    std::scoped_lock lock(g_testPromptSnapshotMutex);
    g_testPromptFileOperationOptionsOverride = options;
}

void HostClearTestPromptFileOperationOptionsOverride() noexcept
{
    std::scoped_lock lock(g_testPromptSnapshotMutex);
    g_testPromptFileOperationOptionsOverride.reset();
}

void HostResetTestPromptRequestCount() noexcept
{
    g_testPromptRequestCount.store(0u, std::memory_order_release);
    std::scoped_lock lock(g_testPromptSnapshotMutex);
    g_testPromptSnapshot    = {};
    g_hasTestPromptSnapshot = false;
}

void HostQueueTestPromptResults(std::initializer_list<HostPromptResult> results)
{
    std::scoped_lock lock(g_testPromptSnapshotMutex);
    g_testPromptResultQueue.assign(results.begin(), results.end());
}

void HostClearTestPromptResultQueue() noexcept
{
    std::scoped_lock lock(g_testPromptSnapshotMutex);
    g_testPromptResultQueue.clear();
}

uint64_t HostGetTestPromptRequestCount() noexcept
{
    return g_testPromptRequestCount.load(std::memory_order_acquire);
}

bool HostGetTestLastPromptDebugSnapshot(HostPromptDebugSnapshot& out) noexcept
{
    std::scoped_lock lock(g_testPromptSnapshotMutex);
    if (! g_hasTestPromptSnapshot)
    {
        return false;
    }

    out = g_testPromptSnapshot;
    return true;
}

size_t HostGetTestSynchronousPayloadRegistrationCount() noexcept
{
    auto& registry = ::detail::GetPostedMessagePayloadRegistry();
    std::scoped_lock lock(registry.mutex);
    const HWND hostWindow = HostFolderWindowHwnd().load(std::memory_order_acquire);
    return static_cast<size_t>(std::ranges::count_if(registry.entriesByToken,
                                                     [hostWindow](const auto& entry) noexcept
    {
        if (entry.second.hwnd != hostWindow)
        {
            return false;
        }
        switch (entry.second.msg)
        {
            case WndMsg::kHostShowPrompt:
            case WndMsg::kHostShowConnectionManager:
            case WndMsg::kHostGetConnectionJsonUtf8:
            case WndMsg::kHostGetConnectionSecret:
            case WndMsg::kHostSetConnectionSecret:
            case WndMsg::kHostDeleteConnectionSecret:
            case WndMsg::kHostPromptConnectionSecret:
            case WndMsg::kHostClearCachedConnectionSecret:
            case WndMsg::kHostUpgradeFtpAnonymousToPassword:
            case WndMsg::kHostOpenViewer: return true;
            default: return false;
        }
    }));
}

LPARAM HostGetTestLastRetiredSynchronousPayloadToken() noexcept
{
    return g_testLastSynchronousPayloadToken.load(std::memory_order_acquire);
}
#endif

bool TryHandleHostServicesWindowMessage(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam, LRESULT& result) noexcept
{
    return GetHostServicesImpl().TryHandleMessage(hwnd, message, wParam, lParam, result);
}
