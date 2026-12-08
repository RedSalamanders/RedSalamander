#include "Terminal.h"
#include "TerminalAccessibility.h"
#include "TerminalInternal.h"
#include "TerminalQuestionView.h"

#include <algorithm>
#include <array>
#include <chrono>
#include <clocale>
#include <cmath>
#include <cstdlib>
#include <cstring>
#include <format>
#include <limits>
#include <new>
#include <numeric>
#include <optional>
#include <ranges>
#include <set>
#include <system_error>
#include <utility>
#include <vector>

#include <UIAutomation.h>
#include <imm.h>
#include <shellapi.h>
#include <shlobj.h>
#include <uxtheme.h>
#include <wincrypt.h>
#include <windowsx.h>

#pragma comment(lib, "crypt32")
#pragma comment(lib, "imm32")
#pragma comment(lib, "advapi32")
#pragma comment(lib, "shell32")
#pragma comment(lib, "uxtheme")

#include <yyjson.h>

#include "Helpers.h"
#include "PaneVisualState.h"
#include "PathUtils.h"
#include "ProcessCommandLine.h"
#include "StringConversion.h"
#include "UnicodeClipboard.h"
#include "WindowMessages.h"
#include "resource.h"
#include <DxUi/DxUi.h>

extern HINSTANCE g_hInstance;

using namespace TerminalPluginDetail;

#include "TerminalSecurity.h"

HRESULT Terminal::setOsc52Policy(Osc52Policy policy, uint32_t maxBytes) noexcept
{
    std::scoped_lock lock(_terminalMutex);
    if (_ghosttyTerminal != nullptr)
    {
        // An absent write effect lets the terminal skip decoding clipboard data denied by policy.
        const void* callback = policy == Osc52Policy::Deny ? nullptr : reinterpret_cast<const void*>(&Terminal::GhosttyClipboardWrite);
        if (_runtime.terminalSet(_ghosttyTerminal, GHOSTTY_TERMINAL_OPT_CLIPBOARD_WRITE, callback) != GHOSTTY_SUCCESS)
        {
            return E_FAIL;
        }
    }
    _osc52MaxBytes.store(maxBytes, std::memory_order_release);
    _osc52Policy.store(policy, std::memory_order_release);
    return S_OK;
}

GhosttyClipboardWriteResult Terminal::handleGhosttyClipboardWrite(const ::GhosttyClipboardWrite* write) noexcept
{
    if (_closing.load(std::memory_order_acquire))
    {
        return GHOSTTY_CLIPBOARD_WRITE_RESULT_DENIED;
    }
    if (_osc52Policy.load(std::memory_order_acquire) == Osc52Policy::Deny)
    {
        return GHOSTTY_CLIPBOARD_WRITE_RESULT_DENIED;
    }
    GhosttyClipboardDataView selected{};
    const GhosttyClipboardWriteResult validation = ValidateGhosttyClipboardWrite(write, _osc52MaxBytes.load(std::memory_order_acquire), selected);
    if (validation != GHOSTTY_CLIPBOARD_WRITE_RESULT_SUCCESS)
    {
        return validation;
    }

    bool expected = false;
    if (! _osc52PostPending.compare_exchange_strong(expected, true, std::memory_order_acq_rel, std::memory_order_acquire))
    {
        return GHOSTTY_CLIPBOARD_WRITE_RESULT_BUSY;
    }

    auto payload = std::unique_ptr<Osc52ClipboardPayload>(new (std::nothrow) Osc52ClipboardPayload());
    if (! payload)
    {
        _osc52PostPending.store(false, std::memory_order_release);
        return GHOSTTY_CLIPBOARD_WRITE_RESULT_IO_ERROR;
    }
    payload->sessionGeneration = _sessionGeneration.load(std::memory_order_acquire);
    if (selected.length != 0u)
    {
        payload->utf8.assign(reinterpret_cast<const char*>(selected.data), selected.length);
    }
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr || ! PostMessagePayload(hwnd, WndMsg::kTerminalClipboardWrite, 0u, std::move(payload)))
    {
        _osc52PostPending.store(false, std::memory_order_release);
        return GHOSTTY_CLIPBOARD_WRITE_RESULT_IO_ERROR;
    }
#if defined(ENABLE_TESTS)
    _debugOsc52PayloadPostCount.fetch_add(1u, std::memory_order_acq_rel);
#endif
    // OSC 52 and OSC 1337 discard this reply, but the ABI still defines
    // SUCCESS as a completed write. The UI-thread post is only queued here, so
    // report BUSY rather than claiming that consent or clipboard I/O succeeded.
    return GHOSTTY_CLIPBOARD_WRITE_RESULT_BUSY;
}

void Terminal::GhosttyClipboardWrite(GhosttyTerminal /*terminal*/, void* userData, const ::GhosttyClipboardWrite* write) noexcept
{
    if (write == nullptr || write->reply == nullptr)
    {
        return;
    }
    auto* self                               = static_cast<Terminal*>(userData);
    const GhosttyClipboardWriteResult result = self != nullptr ? self->handleGhosttyClipboardWrite(write) : GHOSTTY_CLIPBOARD_WRITE_RESULT_DENIED;
#if defined(ENABLE_TESTS)
    if (self != nullptr)
    {
        self->_debugClipboardCallbackCount.fetch_add(1u, std::memory_order_acq_rel);
        self->_debugClipboardReplyResult.store(result, std::memory_order_release);
    }
#endif
    GhosttyClipboardWriteReply reply{};
    reply.size     = sizeof(reply);
    reply.result   = result;
    reply.remember = false;
    write->reply(write, &reply);
#if defined(ENABLE_TESTS)
    if (self != nullptr)
    {
        self->_debugClipboardReplyCount.fetch_add(1u, std::memory_order_acq_rel);
    }
#endif
}

bool Terminal::pasteClipboard() noexcept
{
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr || _ghosttyTerminal == nullptr || _runtime.pasteIsSafe == nullptr || _runtime.pasteEncode == nullptr || _runtime.terminalGet == nullptr)
    {
        return false;
    }

    std::optional<std::wstring> clipboard = ReadBoundedClipboardText(hwnd, _config.pasteMaxBytes);
    if (! clipboard.has_value() || clipboard.value().empty())
    {
        return false;
    }

    std::wstring normalized;
    normalized.reserve(clipboard.value().size());
    for (size_t index = 0u; index < clipboard.value().size(); ++index)
    {
        const wchar_t character = clipboard.value()[index];
        if (character == L'\r')
        {
            if (index + 1u < clipboard.value().size() && clipboard.value()[index + 1u] == L'\n')
            {
                ++index;
            }
            normalized.push_back(L'\n');
        }
        else
        {
            normalized.push_back(character);
        }
    }

    std::optional<std::string> converted = Common::Strings::TryUtf8FromUtf16Strict(normalized);
    SecureZeroMemory(clipboard.value().data(), clipboard.value().size() * sizeof(wchar_t));
    clipboard.reset();
    SecureZeroMemory(normalized.data(), normalized.size() * sizeof(wchar_t));
    normalized.clear();
    if (! converted.has_value() || converted.value().empty() || converted.value().size() > _config.pasteMaxBytes)
    {
        return false;
    }

    std::string source = std::move(converted.value());
    converted.reset();
    const auto wipeSource = wil::scope_exit([&source]() noexcept { SecureZeroMemory(source.data(), source.size()); });
    if (_config.warnOnUnsafePaste && ! _runtime.pasteIsSafe(source.data(), source.size()))
    {
        if (confirmationVisible())
        {
            MessageBeep(MB_ICONWARNING);
            return false;
        }
        _pendingUnsafePaste = std::move(source);
        if (! presentQuestion(TerminalQuestionKind::UnsafePaste))
        {
            MessageBeep(MB_ICONWARNING);
            return false;
        }
        return true;
    }

    return encodePasteSource(std::move(source));
}

bool Terminal::encodePasteSource(std::string source) noexcept
{
    const auto wipeSource = wil::scope_exit([&source]() noexcept { SecureZeroMemory(source.data(), source.size()); });
    if (source.empty() || source.size() > _config.pasteMaxBytes)
    {
        return false;
    }

    bool bracketed = false;
    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.GetTerminalMode(_ghosttyTerminal, GHOSTTY_MODE_BRACKETED_PASTE, bracketed) != GHOSTTY_SUCCESS)
        {
            return false;
        }
    }

    constexpr size_t kBracketedPasteWrapperBytes = 12u;
    if (source.size() > _config.pasteMaxBytes - std::min<size_t>(_config.pasteMaxBytes, kBracketedPasteWrapperBytes))
    {
        return false;
    }
    std::vector<uint8_t> encoded(source.size() + kBracketedPasteWrapperBytes);
    const auto wipeEncoded     = wil::scope_exit([&encoded]() noexcept { SecureZeroMemory(encoded.data(), encoded.size()); });
    size_t written             = 0u;
    const GhosttyResult result = _runtime.pasteEncode(source.data(), source.size(), bracketed, encoded.data(), encoded.size(), &written);
    if (result != GHOSTTY_SUCCESS || written == 0u || written > encoded.size() || written > _config.pasteMaxBytes)
    {
        return false;
    }
    if (! writeInput(std::string_view(reinterpret_cast<const char*>(encoded.data()), written)))
    {
        return false;
    }
    markUserInput(source);
    return true;
}

bool Terminal::confirmationVisible() const noexcept
{
    return _question != nullptr;
}

bool Terminal::presentQuestion(TerminalQuestionKind kind) noexcept
{
    if (_question)
    {
        return false;
    }

    const HWND owner = _windowHandle.load(std::memory_order_acquire);
    if (! owner || _closing.load(std::memory_order_acquire))
    {
        retireQuestion(false);
        return false;
    }

    const uint64_t session = _sessionGeneration.load(std::memory_order_acquire);
    const TerminalTheme theme{
        .sizeBytes               = sizeof(TerminalTheme),
        .dpi                     = _dpi,
        .dark                    = _themeDark ? 1u : 0u,
        .highContrast            = _themeHighContrast ? 1u : 0u,
        .backgroundArgb          = _backgroundArgb,
        .foregroundArgb          = _foregroundArgb,
        .selectionBackgroundArgb = _selectionBackgroundArgb,
        .selectionForegroundArgb = _selectionForegroundArgb,
        .hyperlinkArgb           = _hyperlinkArgb,
    };

    auto question                       = std::make_unique<TerminalQuestionView>(owner, session, kind);
    const std::wstring_view destination = kind == TerminalQuestionKind::Hyperlink ? std::wstring_view(_pendingHyperlink) : std::wstring_view{};
    if (! question->Show(theme, destination) || _closing.load(std::memory_order_acquire) || _windowHandle.load(std::memory_order_acquire) != owner ||
        _sessionGeneration.load(std::memory_order_acquire) != session)
    {
        retireQuestion(false);
        return false;
    }

    _question = std::move(question);
    if (GetCapture() == owner)
    {
        releaseReportedMouseButtons();
        stopSelection();
        if (GetCapture() == owner)
        {
            ReleaseCapture();
        }
    }
    _question->FocusFromOwner();
    return true;
}

void Terminal::retireQuestion(bool restoreFocus) noexcept
{
    auto question = std::move(_question);
    SecureZeroMemory(_pendingUnsafePaste.data(), _pendingUnsafePaste.size());
    _pendingUnsafePaste.clear();
    _pendingHyperlink.clear();
    SecureZeroMemory(_pendingOsc52Text.data(), _pendingOsc52Text.size() * sizeof(wchar_t));
    _pendingOsc52Text.clear();
    if (question && question->Kind() == TerminalQuestionKind::ClipboardWrite)
    {
        _osc52PostPending.store(false, std::memory_order_release);
    }
    if (question && restoreFocus)
    {
        question->RestoreOwnerFocus();
    }
}

void Terminal::resolveQuestion(WPARAM token) noexcept
{
    if (! _question)
    {
        return;
    }
    const std::optional<bool> decision = _question->TakeDecision(token);
    if (! decision)
    {
        return;
    }

    const TerminalQuestionKind kind = _question->Kind();
    const uint64_t session          = _question->Session();
    const HWND owner                = _windowHandle.load(std::memory_order_acquire);
    const auto canApplyDecision     = [&]() noexcept
    {
        return ! _closing.load(std::memory_order_acquire) && _sessionGeneration.load(std::memory_order_acquire) == session &&
               _windowHandle.load(std::memory_order_acquire) == owner && IsWindowVisible(owner) != FALSE && IsIconic(GetAncestor(owner, GA_ROOT)) == FALSE;
    };
    if (! *decision || ! canApplyDecision())
    {
        retireQuestion(true);
        return;
    }

    std::string source         = std::exchange(_pendingUnsafePaste, {});
    std::wstring destination   = std::exchange(_pendingHyperlink, {});
    std::wstring clipboardText = std::exchange(_pendingOsc52Text, {});
    const auto scrub           = wil::scope_exit([&]() noexcept
    {
        SecureZeroMemory(source.data(), source.size());
        SecureZeroMemory(clipboardText.data(), clipboardText.size() * sizeof(wchar_t));
    });
    retireQuestion(true);

    if (! canApplyDecision())
    {
        return;
    }
    switch (kind)
    {
        case TerminalQuestionKind::UnsafePaste: static_cast<void>(encodePasteSource(std::move(source))); break;
        case TerminalQuestionKind::Hyperlink:
            if (_config.hyperlinkPolicy != L"disabled")
            {
                static_cast<void>(openHyperlink(destination));
            }
            break;
        case TerminalQuestionKind::ClipboardWrite:
            if (_osc52Policy.load(std::memory_order_acquire) != Osc52Policy::Deny)
            {
                static_cast<void>(commitOsc52Clipboard(clipboardText));
            }
            break;
    }
}

namespace
{
[[nodiscard]] bool IsSupportedHyperlink(std::wstring_view uri) noexcept
{
    return ! uri.empty() && uri.size() <= kMaximumHyperlinkBytes &&
           (OrdinalString::StartsWithNoCase(uri, L"http://") || OrdinalString::StartsWithNoCase(uri, L"https://") ||
            OrdinalString::StartsWithNoCase(uri, L"mailto:")) &&
           std::ranges::none_of(uri, [](wchar_t character) noexcept { return character < 0x20 || character == 0x7F; });
}
} // namespace

bool Terminal::openHyperlink(std::wstring_view uri) noexcept
{
    if (! IsSupportedHyperlink(uri))
    {
        return false;
    }
    const std::wstring owned(uri);
    const HWND hwnd        = _windowHandle.load(std::memory_order_acquire);
    const HINSTANCE result = ShellExecuteW(hwnd, L"open", owned.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
    return reinterpret_cast<INT_PTR>(result) > 32;
}

bool Terminal::commitOsc52Clipboard(std::wstring_view text) noexcept
{
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    return hwnd != nullptr && Common::Clipboard::TrySetUnicodeText(hwnd, text, Common::Clipboard::EmptyUnicodeTextPolicy::Allow);
}

void Terminal::handleOsc52Clipboard(std::unique_ptr<Osc52ClipboardPayload> payload) noexcept
{
    if (! payload || payload->sessionGeneration != _sessionGeneration.load(std::memory_order_acquire))
    {
        return;
    }
    if (_closing.load(std::memory_order_acquire))
    {
        _osc52PostPending.store(false, std::memory_order_release);
        return;
    }
    std::optional<std::wstring> converted = Common::Strings::TryUtf16FromUtf8Strict(payload->utf8);
    if (! converted.has_value() || converted.value().find(L'\0') != std::wstring::npos)
    {
        _osc52PostPending.store(false, std::memory_order_release);
        MessageBeep(MB_ICONWARNING);
        return;
    }
    std::wstring text        = std::move(converted.value());
    const auto scrubText     = wil::scope_exit([&text]() noexcept { SecureZeroMemory(text.data(), text.size() * sizeof(wchar_t)); });
    const Osc52Policy policy = _osc52Policy.load(std::memory_order_acquire);
    if (policy == Osc52Policy::Deny)
    {
        _osc52PostPending.store(false, std::memory_order_release);
        return;
    }
    if (policy == Osc52Policy::Allow)
    {
        if (! commitOsc52Clipboard(text))
        {
            MessageBeep(MB_ICONWARNING);
        }
        _osc52PostPending.store(false, std::memory_order_release);
        return;
    }
    if (confirmationVisible())
    {
        _osc52PostPending.store(false, std::memory_order_release);
        MessageBeep(MB_ICONWARNING);
        return;
    }
    _pendingOsc52Text = std::move(text);
    if (! presentQuestion(TerminalQuestionKind::ClipboardWrite))
    {
        _osc52PostPending.store(false, std::memory_order_release);
        MessageBeep(MB_ICONWARNING);
    }
}

bool Terminal::activateHyperlinkAt(POINT clientPoint) noexcept
{
    GhosttyGridRef cell{};
    std::vector<uint8_t> bytes;
    size_t required = 0u;
    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.terminalGridRef == nullptr || _runtime.gridRefHyperlinkUri == nullptr ||
            _runtime.terminalGridRef(_ghosttyTerminal, terminalPointFromClient(clientPoint), &cell) != GHOSTTY_SUCCESS)
        {
            return false;
        }
        const GhosttyResult query = _runtime.gridRefHyperlinkUri(&cell, nullptr, 0u, &required);
        if (query == GHOSTTY_SUCCESS && required == 0u)
        {
            return false;
        }
        if (query != GHOSTTY_OUT_OF_SPACE || required == 0u || required > kMaximumHyperlinkBytes)
        {
            MessageBeep(MB_ICONWARNING);
            return true;
        }
        bytes.resize(required);
        size_t written = 0u;
        if (_runtime.gridRefHyperlinkUri(&cell, bytes.data(), bytes.size(), &written) != GHOSTTY_SUCCESS || written == 0u || written > bytes.size())
        {
            return true;
        }
        bytes.resize(written);
    }

    const std::optional<std::wstring> converted =
        Common::Strings::TryUtf16FromUtf8Strict(std::string_view(reinterpret_cast<const char*>(bytes.data()), bytes.size()));
    if (! converted.has_value() || converted.value().empty())
    {
        MessageBeep(MB_ICONWARNING);
        return true;
    }
    const std::wstring& uri = converted.value();
    if (_config.hyperlinkPolicy == L"disabled")
    {
        MessageBeep(MB_ICONWARNING);
        return true;
    }
    if (_config.hyperlinkPolicy == L"ask")
    {
        if (confirmationVisible() || ! IsSupportedHyperlink(uri))
        {
            MessageBeep(MB_ICONWARNING);
            return true;
        }
        _pendingHyperlink = uri;
        if (! presentQuestion(TerminalQuestionKind::Hyperlink))
        {
            MessageBeep(MB_ICONWARNING);
        }
        return true;
    }
    static_cast<void>(openHyperlink(uri));
    return true;
}

#if defined(ENABLE_TESTS)
void Terminal::debugCheckGraphicalQuestions(unsigned int& passed, unsigned int& failed) noexcept
{
    const auto check = [&](bool condition, std::wstring_view description) noexcept
    { Common::DebugSelfTest::Check{L"Terminal graphical questions"}(condition, description, passed, failed); };

    for (const bool embedded : {false, true})
    {
        const HWND priorFocus = GetFocus();
        const wil::unique_hwnd frame(CreateWindowExW(
            WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW, L"STATIC", L"", WS_POPUP | WS_CLIPCHILDREN, 0, 0, 640, 400, nullptr, nullptr, g_hInstance, nullptr));
        wil::unique_hwnd pane;
        if (embedded && frame)
        {
            pane.reset(CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_CLIPCHILDREN, 0, 0, 640, 400, frame.get(), nullptr, g_hInstance, nullptr));
        }
        const HWND parent = embedded ? pane.get() : frame.get();
        Terminal questionTerminal;
        const bool hosted = parent && SUCCEEDED(questionTerminal.createWindow(parent));
        check(hosted, embedded ? L"embedded question Terminal host" : L"floating question Terminal host");
        if (! hosted)
        {
            continue;
        }

        const HWND owner = questionTerminal._window.get();
        questionTerminal._sessionGeneration.store(1u, std::memory_order_release);
        SetWindowPos(owner, nullptr, 0, 0, 640, 400, SWP_NOACTIVATE | SWP_NOZORDER);
        questionTerminal._pendingUnsafePaste = "fixture\r\n";
        const bool shown                     = questionTerminal.presentQuestion(TerminalQuestionKind::UnsafePaste);
        const HWND child                     = GetWindow(owner, GW_CHILD);
        check(shown && child && GetPropW(child, WndMsg::kTerminalQuestionOwnerProperty) == owner && IsWindowVisible(child) == FALSE && GetFocus() == priorFocus,
              L"hidden graphical question has its own owned HWND without taking focus");
        if (! shown || ! child)
        {
            continue;
        }

        const HRESULT engine = questionTerminal.initializeEngine();
        check(SUCCEEDED(engine), L"question test initializes the live VT engine");
        if (SUCCEEDED(engine))
        {
            constexpr std::string_view output = "child output during a question";
            questionTerminal._runtime.terminalVtWrite(questionTerminal._ghosttyTerminal, reinterpret_cast<const uint8_t*>(output.data()), output.size());
            const std::wstring text = questionTerminal.formatScreen();
            check(text.find(L"child output during a question") != std::wstring::npos &&
                      text.find(LoadStringResource(g_hInstance, IDS_TERMINAL_UNSAFE_PASTE_TITLE)) == std::wstring::npos,
                  L"VT output remains readable without question chrome in the transcript");
        }

        questionTerminal.DebugClearCapturedInput();
        const auto terminalKey  = questionTerminal.routeInputMessage(owner, WM_KEYDOWN, VK_ESCAPE, 1);
        const auto terminalChar = questionTerminal.routeInputMessage(owner, WM_CHAR, static_cast<WPARAM>(L'\x1B'), 1);
        check(terminalKey.handled && terminalChar.handled && questionTerminal.confirmationVisible() && questionTerminal.DebugTakeCapturedInput().empty(),
              L"question Escape and translated character stay out of the Terminal input route");
        check(! questionTerminal.presentQuestion(TerminalQuestionKind::Hyperlink) && questionTerminal._pendingUnsafePaste == "fixture\r\n",
              L"overlapping question preserves its original pending request");

        SendMessageW(child, WM_KEYDOWN, VK_ESCAPE, 1);
        SendMessageW(child, WM_KEYDOWN, VK_ESCAPE, (1ll << 30) | 2);
        SendMessageW(child, WM_CHAR, static_cast<WPARAM>(L'\x1B'), 1);
        MSG completion{};
        check(PeekMessageW(&completion, owner, WndMsg::kTerminalQuestionCompleted, WndMsg::kTerminalQuestionCompleted, PM_NOREMOVE) == FALSE,
              L"held or repeated Escape has no early question completion");
        SendMessageW(child, WM_KEYUP, VK_ESCAPE, (1ll << 31) | (1ll << 30) | 1);
        const bool resolved = PeekMessageW(&completion, owner, WndMsg::kTerminalQuestionCompleted, WndMsg::kTerminalQuestionCompleted, PM_REMOVE) != FALSE;
        if (resolved)
        {
            DispatchMessageW(&completion);
        }
        check(resolved && ! questionTerminal.confirmationVisible() && questionTerminal._pendingUnsafePaste.empty() && IsWindow(child) == FALSE &&
                  GetFocus() == priorFocus && questionTerminal.DebugTakeCapturedInput().empty(),
              L"DxUi Escape resolves the owned question once and retires its pending paste");
        const WPARAM staleToken = completion.wParam;

        questionTerminal._osc52PostPending.store(true, std::memory_order_release);
        auto staleClipboard  = std::make_unique<Osc52ClipboardPayload>();
        staleClipboard->utf8 = "prior session";
        questionTerminal.handleOsc52Clipboard(std::move(staleClipboard));
        check(! questionTerminal.confirmationVisible() && questionTerminal._osc52PostPending.load(std::memory_order_acquire),
              L"an earlier clipboard payload cannot consume the live session's admission");

        auto liveClipboard               = std::make_unique<Osc52ClipboardPayload>();
        liveClipboard->sessionGeneration = 1u;
        liveClipboard->utf8              = "fixture clipboard text";
        questionTerminal.handleOsc52Clipboard(std::move(liveClipboard));
        const HWND clipboardChild = GetWindow(owner, GW_CHILD);
        const bool clipboardHosted =
            questionTerminal.confirmationVisible() && clipboardChild && questionTerminal._pendingOsc52Text == L"fixture clipboard text";
        check(clipboardHosted, L"current clipboard request uses its own graphical question");
        if (clipboardHosted)
        {
            SendMessageW(owner, WndMsg::kTerminalQuestionCompleted, staleToken, 0);
            check(questionTerminal.confirmationVisible() && questionTerminal._pendingOsc52Text == L"fixture clipboard text",
                  L"a late answer leaves the replacement question and its payload intact");

            SendMessageW(clipboardChild, WM_KEYDOWN, VK_RETURN, 1);
            SendMessageW(clipboardChild, WM_KEYDOWN, VK_RETURN, (1ll << 30) | 2);
            SendMessageW(clipboardChild, WM_CHAR, L'\r', 1);
            check(PeekMessageW(&completion, owner, WndMsg::kTerminalQuestionCompleted, WndMsg::kTerminalQuestionCompleted, PM_NOREMOVE) == FALSE,
                  L"repeated Enter does not publish an approval while the key is held");
            SendMessageW(clipboardChild, WM_KEYUP, VK_RETURN, (1ll << 31) | (1ll << 30) | 1);
            const bool answered = PeekMessageW(&completion, owner, WndMsg::kTerminalQuestionCompleted, WndMsg::kTerminalQuestionCompleted, PM_REMOVE) != FALSE;
            if (answered)
            {
                DispatchMessageW(&completion);
            }
            check(answered && ! questionTerminal.confirmationVisible() && questionTerminal._pendingOsc52Text.empty() &&
                      ! questionTerminal._osc52PostPending.load(std::memory_order_acquire) && GetFocus() == priorFocus &&
                      questionTerminal.DebugTakeCapturedInput().empty(),
                  L"an inactive question drops the deferred answer and retires its clipboard payload");
        }
        questionTerminal.retireQuestion(false);

        questionTerminal._pendingHyperlink = L"https://example.invalid/synthetic?a=1&b=2";
        const bool hyperlinkHosted         = questionTerminal.presentQuestion(TerminalQuestionKind::Hyperlink);
        const HWND hyperlinkChild          = GetWindow(owner, GW_CHILD);
        check(hyperlinkHosted && hyperlinkChild && GetPropW(hyperlinkChild, WndMsg::kTerminalQuestionOwnerProperty) == owner,
              L"hyperlink confirmation uses the active question host");
        questionTerminal._window.reset();
        check(! questionTerminal.confirmationVisible() && questionTerminal._pendingHyperlink.empty() && IsWindow(hyperlinkChild) == FALSE &&
                  GetFocus() == priorFocus,
              L"owner destruction retires the question window and pending destination");
    }
}
#endif

std::wstring Terminal::quotePath(std::wstring_view path) const
{
    if (_shellKind == ShellKind::CommandPrompt)
    {
        std::wstring quoted = L"\"";
        for (const wchar_t character : path)
        {
            if (character == L'%')
            {
                // cmd expands %NAME% even inside quotes. Move each percent
                // outside the quoted segment and caret-escape it; adjacent
                // segments still form one argument for a launched process.
                quoted.append(L"\"^%\"");
            }
            else
            {
                quoted.push_back(character);
            }
        }
        quoted.push_back(L'\"');
        return quoted;
    }
    std::wstring quoted = L"'";
    for (const wchar_t ch : path)
    {
        if (ch == L'\'' && _shellKind == ShellKind::Posix)
        {
            quoted.append(L"'\\''");
        }
        else
        {
            quoted.push_back(ch);
            if (ch == L'\'')
            {
                quoted.push_back(L'\'');
            }
        }
    }
    quoted.push_back(L'\'');
    return quoted;
}

HRESULT STDMETHODCALLTYPE Terminal::InsertPath(const TerminalPathInsertion* insertion) noexcept
{
    if (insertion == nullptr || insertion->sizeBytes < sizeof(TerminalPathInsertion) || ! validateLocation(insertion->initiatingSourceLocation) ||
        ! validateLocation(insertion->itemLocation) || ! validateLocation(insertion->parentLocation) || ! IsSpanWellFormed(insertion->displayLeaf) ||
        (insertion->mode != TerminalPathInsertionMode::ContextualLeafOrFull && insertion->mode != TerminalPathInsertionMode::AlwaysFull &&
         insertion->mode != TerminalPathInsertionMode::CurrentDirectoryFull))
    {
        return E_INVALIDARG;
    }
    const TerminalLifecycleState lifecycle = _lifecycle.load(std::memory_order_acquire);
    if (lifecycle != TerminalLifecycleState::Starting && lifecycle != TerminalLifecycleState::Running)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
    }
    std::wstring value;
    {
        std::scoped_lock stateLock(_stateMutex);
        const std::wstring initiatingPath = CopyTerminalLocationPath(insertion->initiatingSourceLocation);
        const bool sourcePathMatches      = _sourceLocationKind == TerminalLocationKind::Wsl
                                                ? initiatingPath == _sourceLocationPath
                                                : OrdinalString::EqualsNoCase(std::wstring_view(initiatingPath), std::wstring_view(_sourceLocationPath));
        const bool sourceNamespaceMatches =
            (_sourceLocationKind != TerminalLocationKind::Wsl ||
             OrdinalString::EqualsNoCase(copySpan(insertion->initiatingSourceLocation.wslDistribution), _launchWslDistribution)) &&
            (_sourceLocationKind != TerminalLocationKind::PluginBacked ||
             OrdinalString::EqualsNoCase(copySpan(insertion->initiatingSourceLocation.pluginShortId), _sourcePluginShortId));
        if (insertion->initiatingSource.folderWindowInstanceId != _originalSource.folderWindowInstanceId ||
            insertion->initiatingSource.paneInstanceId != _originalSource.paneInstanceId || insertion->initiatingSourceGeneration != _sourceGeneration ||
            insertion->initiatingSourceLocation.kind != _sourceLocationKind || ! sourcePathMatches || ! sourceNamespaceMatches)
        {
            return E_INVALIDARG;
        }

        const auto compatibleLocation = [&](const TerminalLogicalLocation& location) noexcept
        {
            if (_shellKind == ShellKind::Posix)
            {
                return location.kind == TerminalLocationKind::Wsl && OrdinalString::EqualsNoCase(copySpan(location.wslDistribution), _launchWslDistribution) &&
                       IsSupportedAbsoluteWslPath(copySpan(location.wslAbsolutePath));
            }
            return (location.kind == TerminalLocationKind::WindowsLocal || location.kind == TerminalLocationKind::WindowsUnc) &&
                   IsSupportedAbsoluteWindowsPath(copySpan(location.windowsPath));
        };
        if (insertion->mode != TerminalPathInsertionMode::CurrentDirectoryFull &&
            (! compatibleLocation(insertion->itemLocation) || ! compatibleLocation(insertion->parentLocation)))
        {
            return E_INVALIDARG;
        }
        value = ResolvePathInsertionValue(*insertion, _integrationTrusted, _idleAtPrimaryPrompt, _hasPendingUserInput, _trustedCurrentDirectory);
    }
    if (value.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }
    if (ContainsCommandControl(value))
    {
        return E_INVALIDARG;
    }
    return writeTextInput(quotePath(value)) ? S_OK : HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_MEMORY);
}
