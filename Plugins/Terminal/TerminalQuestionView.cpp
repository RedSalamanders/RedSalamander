#include "TerminalQuestionView.h"
#include "Terminal.h"

#include <algorithm>
#include <atomic>

#include <DxUi/Failure.h>
#include <DxUi/ThemeColors.h>

#include "Helpers.h"
#include "WindowMessages.h"
#include "resource.h"

extern HINSTANCE g_hInstance;

namespace
{
constexpr wchar_t kQuestionWindowClass[] = L"RedSalamander.Terminal.Plugin.Question";
constexpr int kQuestionWidthDip          = 524;
constexpr int kQuestionHeightDip         = 184;
constexpr int kLinkQuestionHeightDip     = 240;
std::atomic_uintptr_t g_nextQuestionToken{1u};

struct QuestionStrings final
{
    UINT title;
    UINT body;
    UINT approve;
    UINT cancel;
};

[[nodiscard]] QuestionStrings GetQuestionStrings(TerminalQuestionKind kind) noexcept
{
    switch (kind)
    {
        case TerminalQuestionKind::UnsafePaste:
            return {IDS_TERMINAL_UNSAFE_PASTE_TITLE, IDS_TERMINAL_UNSAFE_PASTE_MESSAGE, IDS_TERMINAL_UNSAFE_PASTE_ACCEPT, IDS_TERMINAL_UNSAFE_PASTE_CANCEL};
        case TerminalQuestionKind::ClipboardWrite:
            return {IDS_TERMINAL_OSC52_TITLE, IDS_TERMINAL_OSC52_MESSAGE, IDS_TERMINAL_OSC52_ACCEPT, IDS_TERMINAL_OSC52_CANCEL};
        case TerminalQuestionKind::Hyperlink:
            return {IDS_TERMINAL_HYPERLINK_TITLE, IDS_TERMINAL_HYPERLINK_MESSAGE, IDS_TERMINAL_HYPERLINK_ACCEPT, IDS_TERMINAL_HYPERLINK_CANCEL};
    }
    std::unreachable();
}

[[nodiscard]] bool IsActionKey(WPARAM key) noexcept
{
    return key == VK_RETURN || key == VK_ESCAPE || key == VK_SPACE;
}

[[nodiscard]] bool IsArrowKey(WPARAM key) noexcept
{
    return key >= VK_LEFT && key <= VK_DOWN;
}

[[nodiscard]] bool IsOwnerForeground(HWND owner) noexcept
{
    const HWND root = GetAncestor(owner, GA_ROOT);
    return root != nullptr && GetForegroundWindow() == root;
}
} // namespace

TerminalQuestionView::TerminalQuestionView(HWND owner, uint64_t session, TerminalQuestionKind kind) noexcept
    : _owner(owner),
      _session(session),
      _kind(kind),
      _token(g_nextQuestionToken.fetch_add(1u, std::memory_order_relaxed))
{
}

TerminalQuestionView::~TerminalQuestionView() noexcept
{
    _window.reset();
}

bool TerminalQuestionView::UnregisterWindowClass() noexcept
{
    WNDCLASSW existing{};
    return GetClassInfoW(g_hInstance, kQuestionWindowClass, &existing) == FALSE || UnregisterClassW(kQuestionWindowClass, g_hInstance) != FALSE;
}

bool TerminalQuestionView::Show(const TerminalTheme& theme, std::wstring_view destination)
{
    WNDCLASSW windowClass{};
    windowClass.hInstance     = g_hInstance;
    windowClass.lpfnWndProc   = &TerminalQuestionView::WindowProc;
    windowClass.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
    windowClass.lpszClassName = kQuestionWindowClass;
    WNDCLASSW existing{};
    if (GetClassInfoW(g_hInstance, kQuestionWindowClass, &existing) != FALSE)
    {
        if (existing.lpfnWndProc != windowClass.lpfnWndProc)
        {
            return false;
        }
    }
    else if (RegisterClassW(&windowClass) == 0u && GetLastError() != ERROR_CLASS_ALREADY_EXISTS)
    {
        return false;
    }

    _window.reset(CreateWindowExW(0, kQuestionWindowClass, L"", WS_CHILD | WS_CLIPSIBLINGS | WS_TABSTOP, 0, 0, 1, 1, _owner, nullptr, g_hInstance, this));
    if (! _window || ! SetPropW(_window.get(), WndMsg::kTerminalQuestionOwnerProperty, _owner))
    {
        return false;
    }

    // Attach with the final initial size so the first frame uses a single
    // swap-chain allocation. A hidden tab keeps its child hidden as well.
    Resize();
    if (! _host.Attach(_window.get()))
    {
        return false;
    }

    const DxUi::Failure::Scope failureScope;
    const QuestionStrings ids = GetQuestionStrings(_kind);
    auto panel                = std::make_unique<DxUi::CardPanel>();
    std::wstring title        = LoadStringResource(g_hInstance, ids.title);
    panel->SetAccessibleName(title);
    _title = panel->AddChild<DxUi::Label>(std::move(title));
    _title->SetFontRole(DxUi::FontRole::Subtitle);
    std::wstring body = LoadStringResource(g_hInstance, ids.body);
    if (! destination.empty())
    {
        body.append(L"\r\n");
        body.append(destination);
    }
    _bodyViewport = panel->AddChild<DxUi::ScrollPanel>();
    _body         = _bodyViewport->AddChild<DxUi::Label>(std::move(body));
    _body->SetMultiline(true);
    _approve = panel->AddChild<DxUi::Button>(LoadStringResource(g_hInstance, ids.approve));
    _cancel  = panel->AddChild<DxUi::Button>(LoadStringResource(g_hInstance, ids.cancel));
    _approve->SetAccessibleName(std::wstring(_approve->GetText()));
    _cancel->SetAccessibleName(std::wstring(_cancel->GetText()));
    _approve->SetAccessibleAutomationId(L"terminal-question-approve");
    _cancel->SetAccessibleAutomationId(L"terminal-question-cancel");
    _approve->SetPrimary(true);
    _approve->SetOnClick([this]() noexcept { Decide(true); });
    _cancel->SetOnClick([this]() noexcept { Decide(false); });

    _host.SetRoot(std::move(panel));
    _host.SetDefaultButton(_approve);
    _host.SetCancelButton(_cancel);
    _host.SetFocusControl(_approve, false);
    SetTheme(theme);
    ShowWindow(_window.get(), SW_SHOWNA);
    return true;
}

void TerminalQuestionView::Resize() noexcept
{
    RECT client{};
    if (! _window || GetClientRect(_owner, &client) == FALSE)
    {
        return;
    }
    const int width  = client.right - client.left;
    const int height = client.bottom - client.top;
    if (width <= 0 || height <= 0)
    {
        return;
    }

    const int dpi         = static_cast<int>(std::max(GetDpiForWindow(_owner), 96u));
    const int padding     = MulDiv(16, dpi, 96);
    const int childWidth  = std::min(MulDiv(kQuestionWidthDip, dpi, 96), std::max(width - padding, 1));
    const int heightDip   = _kind == TerminalQuestionKind::Hyperlink ? kLinkQuestionHeightDip : kQuestionHeightDip;
    const int childHeight = std::min(MulDiv(heightDip, dpi, 96), std::max(height - padding, 1));
    SetWindowPos(_window.get(), nullptr, (width - childWidth) / 2, (height - childHeight) / 2, childWidth, childHeight, SWP_NOACTIVATE | SWP_NOZORDER);
}

void TerminalQuestionView::SetTheme(const TerminalTheme& theme) noexcept
{
    const DxUi::Failure::Scope failureScope;
    const DxUi::ThemeColors colors{
        .sizeBytes               = sizeof(DxUi::ThemeColors),
        .dpi                     = theme.dpi,
        .backgroundArgb          = theme.backgroundArgb,
        .textArgb                = theme.foregroundArgb,
        .selectionBackgroundArgb = theme.selectionBackgroundArgb,
        .selectionTextArgb       = theme.selectionForegroundArgb,
        .accentArgb              = theme.hyperlinkArgb,
        .darkMode                = theme.dark != 0u,
        .highContrast            = theme.highContrast != 0u,
        .darkBase                = theme.dark != 0u,
    };
    _host.SetTheme(DxUi::MakeThemePalette(colors));
    Layout();
}

void TerminalQuestionView::Layout() noexcept
{
    RECT client{};
    if (! _title || GetClientRect(_window.get(), &client) == FALSE)
    {
        return;
    }

    const float width        = _host.PixelsToDip(static_cast<float>(client.right));
    const float height       = _host.PixelsToDip(static_cast<float>(client.bottom));
    const float padding      = std::min({16.0f, width * 0.06f, height * 0.08f});
    const float right        = width - padding;
    const float bottom       = height - padding;
    const float actionHeight = std::min(36.0f, bottom - padding);
    const float actionTop    = bottom - actionHeight;
    const float actionGap    = std::min(8.0f, width * 0.05f);
    const float actionWidth  = std::min(144.0f, (right - padding - actionGap) * 0.5f);
    const float titleBottom  = std::min(padding + 32.0f, actionTop);
    const float bodyBottom   = std::max(titleBottom, actionTop - 8.0f);

    _title->SetBounds(D2D1::RectF(padding, padding, right, titleBottom));
    _bodyViewport->SetBounds(D2D1::RectF(padding, titleBottom, right, bodyBottom));
    const float viewportHeight = bodyBottom - titleBottom;
    const float bodyWidth      = std::max(1.0f, right - padding - _bodyViewport->GetScrollbarThickness());
    DxUi::DesiredSize desired{};
    const float bodyHeight = SUCCEEDED(_body->Measure({.host = _host}, DxUi::LayoutConstraints::AtMost(bodyWidth), desired))
                                 ? std::max(viewportHeight, desired.sizeDip.height)
                                 : viewportHeight;
    _body->SetBounds(D2D1::RectF(padding, titleBottom, padding + bodyWidth, titleBottom + bodyHeight));
    _bodyViewport->SetContentHeight(bodyHeight);
    _approve->SetBounds(D2D1::RectF(right - 2.0f * actionWidth - actionGap, actionTop, right - actionWidth - actionGap, bottom));
    _cancel->SetBounds(D2D1::RectF(right - actionWidth, actionTop, right, bottom));
}

void TerminalQuestionView::FocusFromOwner() noexcept
{
    if (_window && GetFocus() == _owner && IsWindowVisible(_window.get()) != FALSE && IsOwnerForeground(_owner))
    {
        SetFocus(_window.get());
    }
}

void TerminalQuestionView::RestoreOwnerFocus() noexcept
{
    if (_window && GetFocus() == _window.get() && IsWindowVisible(_owner) != FALSE && IsOwnerForeground(_owner))
    {
        SetFocus(_owner);
    }
}

void TerminalQuestionView::Decide(bool approve) noexcept
{
    if (_decision || ! _window)
    {
        return;
    }

    _decision    = approve;
    _decisionKey = _dispatchActionKey;
    if (_decisionKey == 0u)
    {
        PostDecision();
    }
}

void TerminalQuestionView::PostDecision() noexcept
{
    _decisionPosted = PostMessageW(_owner, WndMsg::kTerminalQuestionCompleted, _token, 0) != FALSE;
    if (! _decisionPosted)
    {
        _decision.reset();
    }
}

std::optional<bool> TerminalQuestionView::TakeDecision(WPARAM token) noexcept
{
    if (token != _token || ! _decisionPosted)
    {
        return {};
    }
    _decisionPosted = false;
    return std::exchange(_decision, std::nullopt);
}

LRESULT CALLBACK TerminalQuestionView::WindowProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept
{
    if (message == WM_NCCREATE)
    {
        const auto* create = reinterpret_cast<const CREATESTRUCTW*>(lParam);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(create->lpCreateParams));
    }

    auto* const self = reinterpret_cast<TerminalQuestionView*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    return self ? self->HandleMessage(hwnd, message, wParam, lParam) : DefWindowProcW(hwnd, message, wParam, lParam);
}

LRESULT TerminalQuestionView::HandleMessage(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept
{
    if (_host.GetHwnd() == hwnd)
    {
        const DxUi::Failure::Scope failureScope;
        if (message == WM_KEYDOWN || message == WM_SYSKEYDOWN)
        {
            if (_decision)
            {
                return 0;
            }
            if (IsActionKey(wParam))
            {
                if (message == WM_SYSKEYDOWN || (lParam & (1ll << 30)) != 0 || (GetKeyState(VK_CONTROL) & 0x8000) != 0)
                {
                    return 0;
                }
                _dispatchActionKey = static_cast<UINT>(wParam);
            }
            else if (IsArrowKey(wParam))
            {
                _host.SetFocusControl(_host.GetFocusControl() == _approve ? _cancel : _approve, false);
            }
        }

        bool handled         = false;
        const LRESULT result = _host.HandleMessage(hwnd, message, wParam, lParam, handled);
        _dispatchActionKey   = 0u;
        if ((message == WM_KEYUP || message == WM_SYSKEYUP) && _decisionKey != 0u && wParam == _decisionKey)
        {
            // Complete after release so repeated keydowns cannot reach the PTY
            // when the Terminal HWND regains focus.
            _decisionKey = 0u;
            PostDecision();
            return 0;
        }
        if (message == WM_KILLFOCUS && _decisionKey != 0u)
        {
            _decisionKey = 0u;
            _decision.reset();
        }
        if (message == WM_SIZE || message == WM_DPICHANGED_AFTERPARENT)
        {
            Layout();
        }
        if (message != WM_NCDESTROY && (handled || (message >= WM_KEYFIRST && message <= WM_KEYLAST)))
        {
            return result;
        }
    }

    if (message == WM_NCDESTROY)
    {
        RemovePropW(hwnd, WndMsg::kTerminalQuestionOwnerProperty);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
        if (_window.get() == hwnd)
        {
            static_cast<void>(_window.release());
        }
    }
    return DefWindowProcW(hwnd, message, wParam, lParam);
}
