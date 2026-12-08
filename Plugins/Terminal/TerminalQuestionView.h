#pragma once

#include <cstdint>
#include <optional>
#include <string_view>

#include <DxUi/DxUi.h>

struct TerminalTheme;

enum class TerminalQuestionKind : uint8_t
{
    UnsafePaste,
    ClipboardWrite,
    Hyperlink,
};

// Owns one presentation and its input on the Terminal UI thread. The answer is
// consumed by the Terminal HWND after the control callback has unwound.
class TerminalQuestionView final
{
public:
    TerminalQuestionView(HWND owner, uint64_t session, TerminalQuestionKind kind) noexcept;
    ~TerminalQuestionView() noexcept;
    TerminalQuestionView(const TerminalQuestionView&)            = delete;
    TerminalQuestionView& operator=(const TerminalQuestionView&) = delete;
    TerminalQuestionView(TerminalQuestionView&&)                 = delete;
    TerminalQuestionView& operator=(TerminalQuestionView&&)      = delete;

    [[nodiscard]] static bool UnregisterWindowClass() noexcept;
    [[nodiscard]] bool Show(const TerminalTheme& theme, std::wstring_view destination);
    void Resize() noexcept;
    void SetTheme(const TerminalTheme& theme) noexcept;
    void FocusFromOwner() noexcept;
    void RestoreOwnerFocus() noexcept;
    [[nodiscard]] std::optional<bool> TakeDecision(WPARAM token) noexcept;
    [[nodiscard]] TerminalQuestionKind Kind() const noexcept
    {
        return _kind;
    }
    [[nodiscard]] uint64_t Session() const noexcept
    {
        return _session;
    }

private:
    static LRESULT CALLBACK WindowProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept;
    [[nodiscard]] LRESULT HandleMessage(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept;
    void Layout() noexcept;
    void Decide(bool approve) noexcept;
    void PostDecision() noexcept;

    HWND _owner       = nullptr;
    uint64_t _session = 0u;
    TerminalQuestionKind _kind;
    WPARAM _token = 0u;
    DxUi::WindowHost _host;
    // Destroy the window and forward WM_NCDESTROY before destroying the host.
    wil::unique_hwnd _window;
    DxUi::Label* _title              = nullptr;
    DxUi::ScrollPanel* _bodyViewport = nullptr;
    DxUi::Label* _body               = nullptr;
    DxUi::Button* _approve           = nullptr;
    DxUi::Button* _cancel            = nullptr;
    std::optional<bool> _decision;
    UINT _dispatchActionKey = 0u;
    UINT _decisionKey       = 0u;
    bool _decisionPosted    = false;
};
