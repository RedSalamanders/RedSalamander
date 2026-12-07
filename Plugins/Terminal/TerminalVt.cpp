#include "Terminal.h"
#include "TerminalAccessibility.h"
#include "TerminalInternal.h"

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
#pragma comment(lib, "d3d11")
#pragma comment(lib, "dxgi")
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
#include <DxUi/FrameRuntime.h>
#include <DxUi/Typography.h>

extern HINSTANCE g_hInstance;

using namespace TerminalPluginDetail;

#include "TerminalVt.h"

GhosttyPoint Terminal::terminalPointFromClient(POINT clientPoint) const noexcept
{
    const float scale    = static_cast<float>(std::max<UINT>(_dpi, 1u)) / 96.0f;
    const int cellWidth  = std::max(1, static_cast<int>(std::lround(_cellWidthDip * scale)));
    const int cellHeight = std::max(1, static_cast<int>(std::lround(_cellHeightDip * scale)));
    const int maximumX   = std::max(0, static_cast<int>(_columns) - 1);
    const int maximumY   = std::max(0, static_cast<int>(_rows) - 1);
    GhosttyPoint point{};
    point.tag                = GHOSTTY_POINT_TAG_VIEWPORT;
    point.value.coordinate.x = static_cast<uint16_t>(std::clamp(static_cast<int>(clientPoint.x) / cellWidth, 0, maximumX));
    point.value.coordinate.y = static_cast<uint32_t>(std::clamp(static_cast<int>(clientPoint.y) / cellHeight, 0, maximumY));
    return point;
}

bool Terminal::updateSelection(POINT clientPoint) noexcept
{
    const GhosttyPoint currentPoint = terminalPointFromClient(clientPoint);
    GhosttyGridRef anchor{};
    GhosttyGridRef current{};
    GhosttySelection selection{};
    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _selectionAnchor == nullptr || _runtime.terminalGridRef == nullptr || _runtime.trackedGridRefSnapshot == nullptr ||
            _runtime.trackedGridRefSnapshot(_selectionAnchor, &anchor) != GHOSTTY_SUCCESS ||
            _runtime.terminalGridRef(_ghosttyTerminal, currentPoint, &current) != GHOSTTY_SUCCESS)
        {
            return false;
        }
        selection.start     = anchor;
        selection.end       = current;
        selection.rectangle = (GetKeyState(VK_MENU) & 0x8000) != 0;
        if (_runtime.terminalSet(_ghosttyTerminal, GHOSTTY_TERMINAL_OPT_SELECTION, &selection) != GHOSTTY_SUCCESS)
        {
            return false;
        }
    }
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
    return true;
}

void Terminal::stopSelection() noexcept
{
    _selecting               = false;
    _selectionAutoScrollRows = 0;
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        KillTimer(hwnd, kSelectionAutoScrollTimer);
    }
    std::scoped_lock lock(_terminalMutex);
    if (_selectionAnchor != nullptr && _runtime.trackedGridRefFree != nullptr)
    {
        _runtime.trackedGridRefFree(_selectionAnchor);
        _selectionAnchor = nullptr;
    }
}

bool Terminal::selectWordAt(POINT clientPoint) noexcept
{
    stopSelection();
    GhosttyGridRef cell{};
    GhosttySelection selection{};
    GhosttyTerminalSelectWordOptions options{};
    options.size = sizeof(options);
    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.terminalGridRef == nullptr || _runtime.terminalSelectWord == nullptr ||
            _runtime.terminalGridRef(_ghosttyTerminal, terminalPointFromClient(clientPoint), &cell) != GHOSTTY_SUCCESS)
        {
            return false;
        }
        options.ref = cell;
        if (_runtime.terminalSelectWord(_ghosttyTerminal, &options, &selection) != GHOSTTY_SUCCESS ||
            _runtime.terminalSet(_ghosttyTerminal, GHOSTTY_TERMINAL_OPT_SELECTION, &selection) != GHOSTTY_SUCCESS)
        {
            return false;
        }
    }
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
    return true;
}

bool Terminal::selectAll() noexcept
{
    stopSelection();
    GhosttySelection selection{};
    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.terminalSelectAll == nullptr ||
            _runtime.terminalSelectAll(_ghosttyTerminal, &selection) != GHOSTTY_SUCCESS ||
            _runtime.terminalSet(_ghosttyTerminal, GHOSTTY_TERMINAL_OPT_SELECTION, &selection) != GHOSTTY_SUCCESS)
        {
            return false;
        }
    }
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
    return true;
}

bool Terminal::copySelection(bool* selectionPresent) noexcept
{
    if (selectionPresent != nullptr)
    {
        *selectionPresent = false;
    }
    std::unique_ptr<uint8_t[]> bytes;
    size_t required      = 0u;
    size_t written       = 0u;
    const auto wipeBytes = wil::scope_exit([&bytes, &required]() noexcept
    {
        if (bytes)
        {
            SecureZeroMemory(bytes.get(), required);
        }
    });
    {
        std::scoped_lock lock(_terminalMutex);
        if (! setSelectionFormatter())
        {
            return false;
        }
        const auto resetSelection =
            wil::scope_exit([this]() noexcept { static_cast<void>(_runtime.formatterSet(_selectionFormatter, GHOSTTY_FORMATTER_OPT_SELECTION, nullptr)); });
        if (_runtime.formatterFormatBuffer(_selectionFormatter, nullptr, 0u, &required) != GHOSTTY_OUT_OF_SPACE || required == 0u ||
            required > _config.maxFormattedBytes)
        {
            return false;
        }
        bytes.reset(new (std::nothrow) uint8_t[required]);
        if (! bytes || _runtime.formatterFormatBuffer(_selectionFormatter, bytes.get(), required, &written) != GHOSTTY_SUCCESS || written == 0u ||
            written > required)
        {
            return false;
        }
    }
    const std::optional<std::wstring> text = Common::Strings::TryUtf16FromUtf8Strict(std::string_view(reinterpret_cast<const char*>(bytes.get()), written));
    if (! text.has_value() || text.value().empty())
    {
        return false;
    }
#if defined(ENABLE_TESTS)
    if (_debugForceNextClipboardCopyFailure.exchange(false, std::memory_order_acq_rel))
    {
        return false;
    }
#endif
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    const bool copied =
        hwnd != nullptr && Common::Clipboard::TrySetUnicodeText(GetAncestor(hwnd, GA_ROOT), text.value(), Common::Clipboard::EmptyUnicodeTextPolicy::Reject);
    if (copied)
    {
        if (selectionPresent != nullptr)
        {
            *selectionPresent = true;
        }
        clearSelection();
    }
    return copied;
}

bool Terminal::hasSelection() noexcept
{
    std::scoped_lock lock(_terminalMutex);
    if (! setSelectionFormatter())
    {
        return false;
    }
    const auto resetSelection =
        wil::scope_exit([this]() noexcept { static_cast<void>(_runtime.formatterSet(_selectionFormatter, GHOSTTY_FORMATTER_OPT_SELECTION, nullptr)); });
    size_t required = 0u;
    return _runtime.formatterFormatBuffer(_selectionFormatter, nullptr, 0u, &required) == GHOSTTY_OUT_OF_SPACE && required != 0u;
}

bool Terminal::setSelectionFormatter() noexcept
{
    // The caller holds _terminalMutex until formatting and clearing the borrowed grid references.
    GhosttySelection selection{};
    return _ghosttyTerminal != nullptr && _selectionFormatter != nullptr &&
           _runtime.terminalGet(_ghosttyTerminal, GHOSTTY_TERMINAL_DATA_SELECTION, &selection) == GHOSTTY_SUCCESS &&
           _runtime.formatterSet(_selectionFormatter, GHOSTTY_FORMATTER_OPT_SELECTION, &selection) == GHOSTTY_SUCCESS;
}

void Terminal::clearSelection() noexcept
{
    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.terminalSet == nullptr ||
            _runtime.terminalSet(_ghosttyTerminal, GHOSTTY_TERMINAL_OPT_SELECTION, nullptr) != GHOSTTY_SUCCESS)
        {
            return;
        }
    }
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
}

bool Terminal::encodeMouse(GhosttyMouseAction action, GhosttyMouseButton button, POINT clientPoint, bool anyButtonPressed) noexcept
{
    if (_mouseEncoder == nullptr || _mouseEvent == nullptr)
    {
        return false;
    }

    GhosttyMouseEncoderSize size{};
    size.size = sizeof(size);
    RECT client{};
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr || GetClientRect(hwnd, &client) == FALSE)
    {
        return false;
    }
    size.screen_width  = static_cast<uint32_t>(std::max(1L, client.right - client.left));
    size.screen_height = static_cast<uint32_t>(std::max(1L, client.bottom - client.top));
    const float scale  = static_cast<float>(std::max<UINT>(_dpi, 1u)) / 96.0f;
    size.cell_width    = static_cast<uint32_t>(std::max(1, static_cast<int>(std::lround(_cellWidthDip * scale))));
    size.cell_height   = static_cast<uint32_t>(std::max(1, static_cast<int>(std::lround(_cellHeightDip * scale))));

    GhosttyMods modifiers = 0u;
    if ((GetKeyState(VK_SHIFT) & 0x8000) != 0)
    {
        modifiers |= GHOSTTY_MODS_SHIFT;
    }
    if ((GetKeyState(VK_CONTROL) & 0x8000) != 0)
    {
        modifiers |= GHOSTTY_MODS_CTRL;
    }
    if ((GetKeyState(VK_MENU) & 0x8000) != 0)
    {
        modifiers |= GHOSTTY_MODS_ALT;
    }

    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.mouseEncoderSetFromTerminal(_mouseEncoder, _ghosttyTerminal) != GHOSTTY_SUCCESS)
        {
            return false;
        }
    }
    const GhosttyResult buttonResult =
        button == GHOSTTY_MOUSE_BUTTON_UNKNOWN ? _runtime.mouseEventClearButton(_mouseEvent) : _runtime.mouseEventSetButton(_mouseEvent, button);
    if (buttonResult != GHOSTTY_SUCCESS || _runtime.mouseEncoderSetOption(_mouseEncoder, GHOSTTY_MOUSE_ENCODER_OPT_SIZE, &size) != GHOSTTY_SUCCESS ||
        _runtime.mouseEncoderSetOption(_mouseEncoder, GHOSTTY_MOUSE_ENCODER_OPT_ANY_BUTTON_PRESSED, &anyButtonPressed) != GHOSTTY_SUCCESS ||
        _runtime.mouseEventSetAction(_mouseEvent, action) != GHOSTTY_SUCCESS || _runtime.mouseEventSetMods(_mouseEvent, modifiers) != GHOSTTY_SUCCESS ||
        _runtime.mouseEventSetPosition(_mouseEvent, GhosttyMousePosition{static_cast<float>(clientPoint.x), static_cast<float>(clientPoint.y)}) !=
            GHOSTTY_SUCCESS)
    {
        return false;
    }

    std::array<uint8_t, 128u> encoded{};
    size_t written       = 0u;
    GhosttyResult result = _runtime.mouseEncoderEncode(_mouseEncoder, _mouseEvent, encoded.data(), encoded.size(), &written);
    if (result == GHOSTTY_SUCCESS)
    {
        return written != 0u && written <= encoded.size() && writeInput(std::string_view(reinterpret_cast<const char*>(encoded.data()), written));
    }
    if (result != GHOSTTY_OUT_OF_SPACE || written == 0u || written > 4096u)
    {
        return false;
    }
    std::vector<uint8_t> overflow(written);
    size_t overflowWritten = 0u;
    result                 = _runtime.mouseEncoderEncode(_mouseEncoder, _mouseEvent, overflow.data(), overflow.size(), &overflowWritten);
    return result == GHOSTTY_SUCCESS && overflowWritten != 0u && overflowWritten <= overflow.size() &&
           writeInput(std::string_view(reinterpret_cast<const char*>(overflow.data()), overflowWritten));
}

void Terminal::NotifyKittyReady(void* context) noexcept
{
    auto* self = static_cast<Terminal*>(context);
    if (self == nullptr || self->_closing.load(std::memory_order_acquire))
    {
        return;
    }
    const HWND hwnd = self->_windowHandle.load(std::memory_order_acquire);
    auto payload    = std::unique_ptr<ReadyWakePayload>(new (std::nothrow) ReadyWakePayload());
    if (hwnd == nullptr || self->_closing.load(std::memory_order_acquire) || ! payload)
    {
        return;
    }
    payload->sessionGeneration = self->_sessionGeneration.load(std::memory_order_acquire);
    static_cast<void>(PostMessagePayload(hwnd, WndMsg::kTerminalKittyReady, 0u, std::move(payload)));
}

void Terminal::releaseReportedMouseButtons() noexcept
{
    for (const GhosttyMouseButton button : kTrackedMouseButtons)
    {
        if (RemoveReportedMouseButton(_reportedMouseButtons, button))
        {
            static_cast<void>(encodeMouse(GHOSTTY_MOUSE_ACTION_RELEASE, button, _reportedMouseLastPoint, _reportedMouseButtons != 0u));
        }
    }
}

void Terminal::scrollViewport(intptr_t rows) noexcept
{
    GhosttyTerminalScrollViewport scroll{};
    scroll.tag         = GHOSTTY_TERMINAL_SCROLL_VIEWPORT_DELTA;
    scroll.value.delta = rows;
    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.terminalScrollViewport(_ghosttyTerminal, scroll) != GHOSTTY_SUCCESS)
        {
            return;
        }
#if defined(ENABLE_TESTS)
        ++_debugScrollViewportMutationCount;
#endif
    }
    updateScrollbar();
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
}

void Terminal::scrollViewportTo(uint64_t row) noexcept
{
    GhosttyTerminalScrollViewport scroll{};
    scroll.tag       = GHOSTTY_TERMINAL_SCROLL_VIEWPORT_ROW;
    scroll.value.row = static_cast<size_t>(std::min<uint64_t>(row, static_cast<uint64_t>((std::numeric_limits<size_t>::max)())));
    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.terminalScrollViewport(_ghosttyTerminal, scroll) != GHOSTTY_SUCCESS)
        {
            return;
        }
    }
    updateScrollbar();
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
}

void Terminal::setLiveFontSize(float fontSizeDip) noexcept
{
    const float clamped = std::clamp(fontSizeDip, 8.0f, 32.0f);
    if (std::abs(clamped - _liveFontSizeDip) < 0.01f)
    {
        return;
    }
    _liveFontSizeDip = clamped;
    discardDeviceResources();
    resizeTerminal();
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
}

void Terminal::handleVerticalScroll(UINT scrollCode) noexcept
{
    GhosttyTerminalScrollbar scrollbar{};
    if (! getScrollbarState(scrollbar))
    {
        return;
    }

    const uint64_t visible       = std::min(scrollbar.len, scrollbar.total);
    const uint64_t maximumOffset = scrollbar.total - visible;
    uint64_t target              = std::min(scrollbar.offset, maximumOffset);
    switch (scrollCode)
    {
        case SB_LINEUP: target = target > 0u ? target - 1u : 0u; break;
        case SB_LINEDOWN:
            if (target < maximumOffset)
            {
                ++target;
            }
            break;
        case SB_PAGEUP: target = target > visible ? target - visible : 0u; break;
        case SB_PAGEDOWN: target += std::min(visible, maximumOffset - target); break;
        case SB_TOP: target = 0u; break;
        case SB_BOTTOM: target = maximumOffset; break;
        case SB_THUMBPOSITION:
        case SB_THUMBTRACK:
        {
            SCROLLINFO info{};
            info.cbSize = sizeof(info);
            info.fMask  = SIF_TRACKPOS;
            if (GetScrollInfo(_windowHandle.load(std::memory_order_acquire), SB_VERT, &info) != FALSE)
            {
                target = static_cast<uint64_t>(std::max(0, info.nTrackPos));
            }
            break;
        }
        case SB_ENDSCROLL:
        default: return;
    }
    scrollViewportTo(std::min(target, maximumOffset));
}

bool Terminal::getScrollbarState(GhosttyTerminalScrollbar& state) noexcept
{
    state = {};
    std::scoped_lock lock(_terminalMutex);
    return _ghosttyTerminal != nullptr && _runtime.terminalGet != nullptr &&
           _runtime.terminalGet(_ghosttyTerminal, GHOSTTY_TERMINAL_DATA_SCROLLBAR, &state) == GHOSTTY_SUCCESS;
}

void Terminal::updateScrollbar() noexcept
{
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr)
    {
        return;
    }

    GhosttyTerminalScrollbar scrollbar{};
    if (! getScrollbarState(scrollbar))
    {
        scrollbar.total = _rows;
        scrollbar.len   = _rows;
    }
    const SCROLLINFO info = MakeTerminalScrollInfo(scrollbar);
    SetScrollInfo(hwnd, SB_VERT, &info, TRUE);
}

void Terminal::updateImeCandidatePosition() noexcept
{
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr)
    {
        return;
    }
    uint16_t cursorX      = 0u;
    uint16_t cursorY      = 0u;
    bool cursorInViewport = false;
    if (_renderState != nullptr)
    {
        static_cast<void>(_runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_HAS_VALUE, &cursorInViewport));
        if (cursorInViewport)
        {
            static_cast<void>(_runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_X, &cursorX));
            static_cast<void>(_runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_Y, &cursorY));
        }
    }
    const float scale = static_cast<float>(std::max<UINT>(_dpi, 1u)) / 96.0f;
    const LONG x      = static_cast<LONG>(std::lround(static_cast<float>(cursorX) * _cellWidthDip * scale));
    const LONG y      = static_cast<LONG>(std::lround(static_cast<float>(cursorY + 1u) * _cellHeightDip * scale));
    HIMC inputContext = ImmGetContext(hwnd);
    if (inputContext == nullptr)
    {
        return;
    }
    const auto releaseContext = wil::scope_exit([hwnd, inputContext]() noexcept { static_cast<void>(ImmReleaseContext(hwnd, inputContext)); });
    CANDIDATEFORM candidate{};
    candidate.dwStyle      = CFS_CANDIDATEPOS;
    candidate.ptCurrentPos = POINT{x, y};
    static_cast<void>(ImmSetCandidateWindow(inputContext, &candidate));
    COMPOSITIONFORM composition{};
    composition.dwStyle      = CFS_POINT;
    composition.ptCurrentPos = POINT{x, y};
    static_cast<void>(ImmSetCompositionWindow(inputContext, &composition));
}

bool Terminal::encodeSpecialKey(WPARAM virtualKey, LPARAM keyData, bool released) noexcept
{
    const GhosttyKey key = GhosttyKeyFromVirtualKey(virtualKey);
    if (key == GHOSTTY_KEY_UNIDENTIFIED || _keyEncoder == nullptr || _keyEvent == nullptr)
    {
        return false;
    }
    if (virtualKey == VK_F4 && (GetKeyState(VK_MENU) & 0x8000) != 0)
    {
        return false;
    }

    GhosttyMods modifiers = 0u;
    if ((GetKeyState(VK_SHIFT) & 0x8000) != 0)
    {
        modifiers |= GHOSTTY_MODS_SHIFT;
    }
    if ((GetKeyState(VK_CONTROL) & 0x8000) != 0)
    {
        modifiers |= GHOSTTY_MODS_CTRL;
    }
    if ((GetKeyState(VK_MENU) & 0x8000) != 0)
    {
        modifiers |= GHOSTTY_MODS_ALT;
    }
    if ((GetKeyState(VK_LWIN) & 0x8000) != 0 || (GetKeyState(VK_RWIN) & 0x8000) != 0)
    {
        modifiers |= GHOSTTY_MODS_SUPER;
    }
    if ((GetKeyState(VK_CAPITAL) & 1) != 0)
    {
        modifiers |= GHOSTTY_MODS_CAPS_LOCK;
    }
    if ((GetKeyState(VK_NUMLOCK) & 1) != 0)
    {
        modifiers |= GHOSTTY_MODS_NUM_LOCK;
    }

    {
        std::scoped_lock lock(_terminalMutex);
        if (_ghosttyTerminal == nullptr || _runtime.keyEncoderSetFromTerminal(_keyEncoder, _ghosttyTerminal) != GHOSTTY_SUCCESS)
        {
            return false;
        }
    }
    const GhosttyKeyAction action =
        released ? GHOSTTY_KEY_ACTION_RELEASE : ((keyData & (static_cast<LPARAM>(1u) << 30u)) != 0 ? GHOSTTY_KEY_ACTION_REPEAT : GHOSTTY_KEY_ACTION_PRESS);
    if (_runtime.keyEventSetAction(_keyEvent, action) != GHOSTTY_SUCCESS || _runtime.keyEventSetKey(_keyEvent, key) != GHOSTTY_SUCCESS ||
        _runtime.keyEventSetMods(_keyEvent, modifiers) != GHOSTTY_SUCCESS || _runtime.keyEventSetUtf8(_keyEvent, GhosttyString{}) != GHOSTTY_SUCCESS ||
        _runtime.keyEventSetUnshiftedCodepoint(_keyEvent, 0u) != GHOSTTY_SUCCESS)
    {
        return false;
    }

    const auto writeEncodedInput = [&](std::string_view bytes) noexcept
    {
        if (! writeInput(bytes) || released)
        {
            return;
        }
        markUserInput(bytes);
        // TranslateMessage still delivers WM_CHAR after a Ghostty-encoded keydown for
        // keys that produce a character (Return/Escape). Do not arm for arrows/F-keys.
        if (VirtualKeyProducesTranslatedCharacter(virtualKey))
        {
            MarkTranslatedCharacterConsumed(_translatedCharacterSuppressionPending);
        }
        if (virtualKey == VK_RETURN)
        {
            scrollViewportTo((std::numeric_limits<uint64_t>::max)());
        }
    };

    std::array<uint8_t, 128u> encoded{};
    size_t length        = 0u;
    GhosttyResult result = _runtime.keyEncoderEncode(_keyEncoder, _keyEvent, encoded.data(), encoded.size(), &length);
    if (result == GHOSTTY_SUCCESS)
    {
        if (length > encoded.size())
        {
            return false;
        }
        if (length != 0u)
        {
            writeEncodedInput(std::string_view(reinterpret_cast<const char*>(encoded.data()), length));
        }
        return true;
    }
    if (result != GHOSTTY_OUT_OF_SPACE || length == 0u || length > 4096u)
    {
        return false;
    }
    std::vector<uint8_t> overflow(length);
    size_t written = 0u;
    result         = _runtime.keyEncoderEncode(_keyEncoder, _keyEvent, overflow.data(), overflow.size(), &written);
    if (result != GHOSTTY_SUCCESS || written > overflow.size())
    {
        return false;
    }
    writeEncodedInput(std::string_view(reinterpret_cast<const char*>(overflow.data()), written));
    return true;
}

void Terminal::resizeTerminal() noexcept
{
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr)
    {
        return;
    }
    RECT client{};
    GetClientRect(hwnd, &client);
    const int width        = client.right - client.left;
    const int height       = client.bottom - client.top;
    const bool emptyClient = width <= 0 || height <= 0;
    if (emptyClient)
    {
        // Open and hidden/swapped panes have no usable layout yet. Preserve
        // the current grid until the host supplies a nonzero client size.
        return;
    }
    updateCellMetrics();
    const int cellWidth    = std::max(1, static_cast<int>(std::lround(_cellWidthDip * static_cast<float>(_dpi) / 96.0f)));
    const int cellHeight   = std::max(1, static_cast<int>(std::lround(_cellHeightDip * static_cast<float>(_dpi) / 96.0f)));
    const uint16_t columns = static_cast<uint16_t>(std::clamp(width / cellWidth, 1, static_cast<int>((std::numeric_limits<uint16_t>::max)())));
    const uint16_t rows    = static_cast<uint16_t>(std::clamp(height / cellHeight, 1, static_cast<int>((std::numeric_limits<uint16_t>::max)())));
    if (_ptyClientSizeSynced && columns == _columns && rows == _rows)
    {
        return;
    }
    _columns = columns;
    _rows    = rows;

    {
        std::scoped_lock teardownLock(_sessionTeardownMutex);
        if (_pseudoConsole)
        {
            static_cast<void>(ResizePseudoConsole(
                _pseudoConsole.get(),
                COORD{static_cast<SHORT>(std::min<uint16_t>(_columns, SHRT_MAX)), static_cast<SHORT>(std::min<uint16_t>(_rows, SHRT_MAX))}));
            _ptyClientSizeSynced = true;
        }
    }
    std::scoped_lock lock(_terminalMutex);
    if (_ghosttyTerminal != nullptr)
    {
        static_cast<void>(_runtime.terminalResize(_ghosttyTerminal, _columns, _rows, static_cast<uint32_t>(cellWidth), static_cast<uint32_t>(cellHeight)));
    }
}

void Terminal::updateCellMetrics() noexcept
{
    if (_cellMetricsValid)
    {
        return;
    }

    _cellWidthDip     = std::max(1.0f, _liveFontSizeDip * 0.62f);
    _cellHeightDip    = std::max(1.0f, _liveFontSizeDip * 1.40f);
    _cellMetricsValid = true;
    if (FAILED(ensureTextResources()) || ! _dwriteFactory || ! _textFormat)
    {
        return;
    }

    wil::com_ptr_nothrow<IDWriteTextLayout> layout;
    constexpr wchar_t kCellMeasureText[] = L"M";
    if (FAILED(_dwriteFactory->CreateTextLayout(kCellMeasureText, 1u, _textFormat.get(), _liveFontSizeDip * 4.0f, _liveFontSizeDip * 4.0f, layout.put())))
    {
        return;
    }

    DWRITE_TEXT_METRICS metrics{};
    if (FAILED(layout->GetMetrics(&metrics)) || metrics.widthIncludingTrailingWhitespace <= 0.0f || metrics.height <= 0.0f)
    {
        return;
    }

    const float scale      = static_cast<float>(std::max<UINT>(_dpi, 1u)) / 96.0f;
    const int cellWidthPx  = std::max(1, static_cast<int>(std::lround(metrics.widthIncludingTrailingWhitespace * scale)));
    const int cellHeightPx = std::max(1, static_cast<int>(std::lround(metrics.height * scale)));
    _cellWidthDip          = static_cast<float>(cellWidthPx) / scale;
    _cellHeightDip         = static_cast<float>(cellHeightPx) / scale;
}

namespace
{
// Nerd Font / powerline glyphs live in the Unicode private use areas: U+E000-U+F8FF in the BMP, and
// planes 15/16 reached through high surrogates U+DB80-U+DBFF. Those ranges deliberately have no
// system font fallback, so a font without them paints .notdef boxes instead of substituting.
[[nodiscard]] bool ContainsPrivateUseCodepoint(std::wstring_view text) noexcept
{
    for (const wchar_t unit : text)
    {
        if ((unit >= 0xE000u && unit <= 0xF8FFu) || (unit >= 0xDB80u && unit <= 0xDBFFu))
        {
            return true;
        }
    }
    return false;
}

// A powerline separator, a powerline rounded separator, and a folder icon: enough to tell a
// Nerd-Font-patched family from a plain one without probing thousands of codepoints.
constexpr std::array<UINT32, 3u> kIconGlyphProbeCodepoints{{0xE0B0u, 0xE0B4u, 0xF07Bu}};
} // namespace

std::wstring Terminal::resolveFontFamily() noexcept
{
    if (! _resolvedFontFamily.empty())
    {
        return _resolvedFontFamily;
    }

    // Monospace fallback chain. DxUi::Typography::CreateTextFormat is deliberately
    // not used here: its GetFallbackFamilyName resolves an unknown family to the proportional
    // Segoe UI, which would destroy a character grid.
    const std::array<std::wstring_view, 3u> chain{
        {std::wstring_view(_config.fontFamily), std::wstring_view(L"Cascadia Mono"), std::wstring_view(DxUi::Typography::kUiMonospaceFamily)}};
    std::wstring resolved(_config.fontFamily);
    _configuredFontAvailable = false;
    for (size_t index = 0u; index < chain.size(); ++index)
    {
        if (chain[index].empty() || chain[index].size() > DxUi::Typography::kMaxDWriteFamilyNameLength)
        {
            continue;
        }
        const std::wstring candidate(chain[index]);
        if (! DxUi::Typography::IsFontFamilyAvailable(_dwriteFactory.get(), candidate.c_str()))
        {
            continue;
        }
        resolved                 = candidate;
        _configuredFontAvailable = index == 0u;
        break;
    }

    _resolvedFontFamily        = std::move(resolved);
    _iconGlyphCoverageProbed   = false;
    _resolvedFontHasIconGlyphs = true;
    if (! _configuredFontAvailable)
    {
        Debug::Warning(L"Terminal font family '{}' is not available; falling back to '{}'.", _config.fontFamily, _resolvedFontFamily);
    }
    return _resolvedFontFamily;
}

void Terminal::noteIconGlyphRequested() noexcept
{
    _iconGlyphRequested = true;
    if (_iconGlyphCoverageProbed)
    {
        return;
    }
    _iconGlyphCoverageProbed   = true;
    _resolvedFontHasIconGlyphs = true;
    if (! _dwriteFactory || _resolvedFontFamily.empty())
    {
        return;
    }

    wil::com_ptr_nothrow<IDWriteFontCollection> fontCollection;
    if (FAILED(_dwriteFactory->GetSystemFontCollection(fontCollection.put(), TRUE)))
    {
        return;
    }
    UINT32 familyIndex = 0u;
    BOOL familyExists  = FALSE;
    if (FAILED(fontCollection->FindFamilyName(_resolvedFontFamily.c_str(), &familyIndex, &familyExists)) || familyExists != TRUE)
    {
        return;
    }
    wil::com_ptr_nothrow<IDWriteFontFamily> fontFamily;
    if (FAILED(fontCollection->GetFontFamily(familyIndex, fontFamily.put())))
    {
        return;
    }
    wil::com_ptr_nothrow<IDWriteFont> font;
    if (FAILED(fontFamily->GetFirstMatchingFont(DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STRETCH_NORMAL, DWRITE_FONT_STYLE_NORMAL, font.put())))
    {
        return;
    }
    wil::com_ptr_nothrow<IDWriteFontFace> fontFace;
    if (FAILED(font->CreateFontFace(fontFace.put())))
    {
        return;
    }

    std::array<UINT16, kIconGlyphProbeCodepoints.size()> glyphIndices{};
    if (FAILED(fontFace->GetGlyphIndices(kIconGlyphProbeCodepoints.data(), static_cast<UINT32>(kIconGlyphProbeCodepoints.size()), glyphIndices.data())))
    {
        return;
    }
    // Glyph index 0 is .notdef, so a family that maps none of the probe codepoints has no coverage.
    _resolvedFontHasIconGlyphs = std::ranges::any_of(glyphIndices, [](UINT16 glyphIndex) noexcept { return glyphIndex != 0u; });
    if (! _resolvedFontHasIconGlyphs)
    {
        Debug::Warning(L"Terminal font family '{}' has no private-use (Nerd Font) glyph coverage.", _resolvedFontFamily);
    }
}

bool Terminal::fontNoticeVisible() const noexcept
{
    if (_fontNoticeDismissed)
    {
        return false;
    }
    // The Find surface occupies the same top strip, and a confirmation owns the whole pane. Neither
    // is a good moment to advertise a font problem.
    if (_commandSurfaceKind != CommandSurfaceKind::None || confirmationVisible())
    {
        return false;
    }
    // Missing coverage is only worth reporting once the screen actually asks for such a glyph, so a
    // deliberate plain-Consolas user is never nagged.
    return ! _configuredFontAvailable || (_iconGlyphRequested && ! _resolvedFontHasIconGlyphs);
}

std::wstring Terminal::fontNoticeText() const noexcept
{
    if (! _configuredFontAvailable)
    {
        return FormatStringResource(g_hInstance, IDS_TERMINAL_FONT_UNAVAILABLE, _config.fontFamily, _resolvedFontFamily);
    }
    return FormatStringResource(g_hInstance, IDS_TERMINAL_FONT_MISSING_GLYPHS, _resolvedFontFamily);
}

void Terminal::drawFontNotice(float widthDip, float heightDip) noexcept
{
    _fontNoticeDismissRect = D2D1::RectF(0.0f, 0.0f, 0.0f, 0.0f);
    if (! fontNoticeVisible() || ! _renderTarget || ! _foregroundBrush || ! _overlayTextFormat)
    {
        return;
    }
    if (widthDip < kFontNoticeMinimumWidthDip || heightDip < kFontNoticeHeightDip + kFontNoticeMarginDip * 2.0f)
    {
        // A pane too small to hold the banner keeps all of its rows for the shell instead.
        return;
    }

    const D2D1_RECT_F banner =
        D2D1::RectF(kFontNoticeMarginDip, kFontNoticeMarginDip, widthDip - kFontNoticeMarginDip, kFontNoticeMarginDip + kFontNoticeHeightDip);
    const uint32_t bannerArgb = _themeHighContrast ? _backgroundArgb : (_themeDark ? _backgroundArgb : 0xFFF7F7F7u);
    _foregroundBrush->SetColor(DxUi::ColorFromArgb(bannerArgb));
    _renderTarget->FillRectangle(banner, _foregroundBrush.get());
    _foregroundBrush->SetColor(DxUi::ColorFromArgb(_foregroundArgb));
    _renderTarget->DrawRectangle(banner, _foregroundBrush.get(), 1.0f);

    const D2D1_RECT_F dismiss     = D2D1::RectF(banner.right - kFontNoticeDismissWidthDip - 4.0f, banner.top + 4.0f, banner.right - 4.0f, banner.bottom - 4.0f);
    const std::wstring message    = fontNoticeText();
    const D2D1_RECT_F messageRect = D2D1::RectF(banner.left + 10.0f, banner.top + 5.0f, dismiss.left - 8.0f, banner.bottom - 3.0f);
    _renderTarget->DrawTextW(
        message.data(), static_cast<UINT32>(message.size()), _overlayTextFormat.get(), messageRect, _foregroundBrush.get(), D2D1_DRAW_TEXT_OPTIONS_CLIP);

    _foregroundBrush->SetColor(DxUi::ColorFromArgb(_selectionBackgroundArgb));
    _renderTarget->FillRectangle(dismiss, _foregroundBrush.get());
    const std::wstring dismissText = LoadStringResource(g_hInstance, IDS_TERMINAL_FONT_NOTICE_DISMISS);
    _foregroundBrush->SetColor(DxUi::ColorFromArgb(_selectionForegroundArgb));
    _renderTarget->DrawTextW(
        dismissText.data(), static_cast<UINT32>(dismissText.size()), _overlayTextFormat.get(), dismiss, _foregroundBrush.get(), D2D1_DRAW_TEXT_OPTIONS_CLIP);
    _fontNoticeDismissRect = dismiss;
}

bool Terminal::handleFontNoticeClick(POINT clientPoint) noexcept
{
    if (! fontNoticeVisible() || _fontNoticeDismissRect.right <= _fontNoticeDismissRect.left)
    {
        return false;
    }
    const float scale = 96.0f / static_cast<float>(std::max<UINT>(_dpi, 1u));
    const D2D1_POINT_2F point{static_cast<float>(clientPoint.x) * scale, static_cast<float>(clientPoint.y) * scale};
    if (point.x < _fontNoticeDismissRect.left || point.x > _fontNoticeDismissRect.right || point.y < _fontNoticeDismissRect.top ||
        point.y > _fontNoticeDismissRect.bottom)
    {
        return false;
    }
    _fontNoticeDismissed = true;
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
    return true;
}

HRESULT Terminal::ensureTextResources() noexcept
{
    if (! _dwriteFactory)
    {
        const HRESULT hr = DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), reinterpret_cast<IUnknown**>(_dwriteFactory.put()));
        if (FAILED(hr))
        {
            return hr;
        }
    }
    const std::wstring resolvedFamily = resolveFontFamily();
    const auto createTextFormat =
        [this, &resolvedFamily](DWRITE_FONT_WEIGHT weight, DWRITE_FONT_STYLE style, wil::com_ptr<IDWriteTextFormat>& output) noexcept -> HRESULT
    {
        if (output)
        {
            return S_OK;
        }
        const HRESULT hr = _dwriteFactory->CreateTextFormat(
            resolvedFamily.c_str(), nullptr, weight, style, DWRITE_FONT_STRETCH_NORMAL, _liveFontSizeDip, L"en-us", output.put());
        if (FAILED(hr))
        {
            return hr;
        }
        static_cast<void>(output->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP));
        static_cast<void>(output->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_LEADING));
        static_cast<void>(output->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_NEAR));
        return S_OK;
    };

    HRESULT hr = createTextFormat(DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL, _textFormat);
    if (SUCCEEDED(hr))
    {
        hr = createTextFormat(DWRITE_FONT_WEIGHT_BOLD, DWRITE_FONT_STYLE_NORMAL, _boldTextFormat);
    }
    if (SUCCEEDED(hr))
    {
        hr = createTextFormat(DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_ITALIC, _italicTextFormat);
    }
    if (SUCCEEDED(hr))
    {
        hr = createTextFormat(DWRITE_FONT_WEIGHT_BOLD, DWRITE_FONT_STYLE_ITALIC, _boldItalicTextFormat);
    }
    if (SUCCEEDED(hr))
    {
        hr = createTextFormat(DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STYLE_NORMAL, _overlayTextFormat);
    }
    if (SUCCEEDED(hr))
    {
        hr = createTextFormat(DWRITE_FONT_WEIGHT_BOLD, DWRITE_FONT_STYLE_NORMAL, _overlayBoldTextFormat);
    }
    if (FAILED(hr))
    {
        return hr;
    }
    static_cast<void>(_overlayTextFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_WRAP));
    static_cast<void>(_overlayBoldTextFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_WRAP));
    return S_OK;
}

namespace
{
[[nodiscard]] bool HasMonitorOutput(IDXGIAdapter& adapter, HMONITOR monitor) noexcept
{
    if (monitor == nullptr)
    {
        return false;
    }

    wil::com_ptr_nothrow<IDXGIOutput> output;
    for (UINT index = 0u; SUCCEEDED(adapter.EnumOutputs(index, output.put())); ++index)
    {
        DXGI_OUTPUT_DESC descriptor{};
        if (SUCCEEDED(output->GetDesc(&descriptor)) && descriptor.AttachedToDesktop != FALSE && descriptor.Monitor == monitor)
        {
            return true;
        }
    }
    return false;
}

[[nodiscard]] wil::com_ptr_nothrow<IDXGIAdapter1> FindTerminalPresentAdapter(HMONITOR monitor) noexcept
{
    wil::com_ptr_nothrow<IDXGIFactory1> factory;
    if (monitor == nullptr || FAILED(CreateDXGIFactory1(IID_PPV_ARGS(factory.put()))))
    {
        return {};
    }

    wil::com_ptr_nothrow<IDXGIAdapter1> adapter;
    for (UINT index = 0u; SUCCEEDED(factory->EnumAdapters1(index, adapter.put())); ++index)
    {
        if (HasMonitorOutput(*adapter.get(), monitor))
        {
            return adapter;
        }
    }
    return {};
}

[[nodiscard]] HRESULT BindTerminalSwapChainBuffer(IDXGISwapChain1& swapChain, ID2D1DeviceContext& target, UINT dpi) noexcept
{
    wil::com_ptr_nothrow<IDXGISurface> surface;
    RETURN_IF_FAILED(swapChain.GetBuffer(0u, IID_PPV_ARGS(surface.put())));
    const auto properties =
        D2D1::BitmapProperties1(D2D1_BITMAP_OPTIONS_TARGET | D2D1_BITMAP_OPTIONS_CANNOT_DRAW,
                               D2D1::PixelFormat(DXGI_FORMAT_B8G8R8A8_UNORM, D2D1_ALPHA_MODE_IGNORE),
                               static_cast<float>(dpi),
                               static_cast<float>(dpi));
    wil::com_ptr_nothrow<ID2D1Bitmap1> bitmap;
    RETURN_IF_FAILED(target.CreateBitmapFromDxgiSurface(surface.get(), &properties, bitmap.put()));
    target.SetTarget(bitmap.get());
    return S_OK;
}
}

HRESULT Terminal::createFlipRenderTarget(HWND hwnd, D2D1_SIZE_U size, IDXGIAdapter* adapter, D3D_DRIVER_TYPE driverType) noexcept
{
    wil::com_ptr_nothrow<ID3D11Device> graphicsDevice;
    wil::com_ptr_nothrow<ID3D11DeviceContext> immediateContext;
    RETURN_IF_FAILED(D3D11CreateDevice(adapter,
                                      driverType,
                                      nullptr,
                                      D3D11_CREATE_DEVICE_BGRA_SUPPORT,
                                      nullptr,
                                      0u,
                                      D3D11_SDK_VERSION,
                                      graphicsDevice.put(),
                                      nullptr,
                                      immediateContext.put()));
    wil::com_ptr_nothrow<IDXGIDevice> dxgiDevice;
    RETURN_IF_FAILED(graphicsDevice.query_to(dxgiDevice.put()));
    wil::com_ptr_nothrow<IDXGIAdapter> actualAdapter;
    RETURN_IF_FAILED(dxgiDevice->GetAdapter(actualAdapter.put()));
    if (driverType != D3D_DRIVER_TYPE_WARP)
    {
        DXGI_ADAPTER_DESC adapterDescription{};
        RETURN_IF_FAILED(actualAdapter->GetDesc(&adapterDescription));
        constexpr UINT microsoftVendorId = 0x1414u;
        constexpr UINT basicRenderDeviceId = 0x008cu;
        if (adapterDescription.VendorId == microsoftVendorId && adapterDescription.DeviceId == basicRenderDeviceId)
        {
            // Use the HWND compatibility target on the Microsoft Basic Render driver.
            return DXGI_ERROR_UNSUPPORTED;
        }
    }
    wil::com_ptr_nothrow<IDXGIFactory2> dxgiFactory;
    RETURN_IF_FAILED(actualAdapter->GetParent(IID_PPV_ARGS(dxgiFactory.put())));

    wil::com_ptr_nothrow<IDXGISwapChain1> swapChain;
    wil::com_ptr_nothrow<ID2D1DeviceContext> drawingContext;
    auto discardOnFailure = wil::scope_exit([&]() noexcept
    {
        drawingContext.reset();
        swapChain.reset();
        immediateContext->ClearState();
        immediateContext->Flush();
    });

    DXGI_SWAP_CHAIN_DESC1 descriptor{};
    descriptor.Width            = size.width;
    descriptor.Height           = size.height;
    descriptor.Format           = DXGI_FORMAT_B8G8R8A8_UNORM;
    descriptor.SampleDesc.Count = 1u;
    descriptor.BufferUsage      = DXGI_USAGE_RENDER_TARGET_OUTPUT;
    descriptor.BufferCount      = 2u;
    descriptor.Scaling          = DXGI_SCALING_STRETCH;
    // Terminal clears and redraws the whole target in each WM_PAINT.
    descriptor.SwapEffect = DXGI_SWAP_EFFECT_FLIP_DISCARD;
    descriptor.AlphaMode  = DXGI_ALPHA_MODE_IGNORE;
    RETURN_IF_FAILED(dxgiFactory->CreateSwapChainForHwnd(graphicsDevice.get(), hwnd, &descriptor, nullptr, nullptr, swapChain.put()));
    RETURN_IF_FAILED(dxgiFactory->MakeWindowAssociation(hwnd, DXGI_MWA_NO_ALT_ENTER));

    wil::com_ptr_nothrow<ID2D1Device> drawingDevice;
    RETURN_IF_FAILED(_d2dFactory->CreateDevice(dxgiDevice.get(), drawingDevice.put()));
    RETURN_IF_FAILED(drawingDevice->CreateDeviceContext(D2D1_DEVICE_CONTEXT_OPTIONS_NONE, drawingContext.put()));
    drawingContext->SetDpi(static_cast<float>(_dpi), static_cast<float>(_dpi));
    RETURN_IF_FAILED(BindTerminalSwapChainBuffer(*swapChain.get(), *drawingContext.get(), _dpi));

    _renderTarget.attach(drawingContext.detach());
    _presentAdapter       = std::move(actualAdapter);
    _presentDeviceContext = std::move(immediateContext);
    _renderSwapChain      = std::move(swapChain);
    discardOnFailure.release();
    return S_OK;
}

HRESULT Terminal::ensureDeviceResources() noexcept
{
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr)
    {
        return E_HANDLE;
    }
    const HMONITOR monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
    if (_renderTarget && monitor != _renderMonitor)
    {
        if (! _presentAdapter || ! HasMonitorOutput(*_presentAdapter.get(), monitor))
        {
            discardDeviceResources();
        }
        _renderMonitor = monitor;
    }

    RETURN_IF_FAILED(ensureTextResources());
    if (! _renderTarget)
    {
        RECT client{};
        RETURN_IF_WIN32_BOOL_FALSE(GetClientRect(hwnd, &client));
        const D2D1_SIZE_U size =
            D2D1::SizeU(static_cast<UINT32>(std::max(0L, client.right - client.left)), static_cast<UINT32>(std::max(0L, client.bottom - client.top)));
        if (size.width == 0u || size.height == 0u)
        {
            return S_FALSE;
        }
        if (! _d2dFactory)
        {
            RETURN_IF_FAILED(D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, _d2dFactory.put()));
        }

        const auto adapter = FindTerminalPresentAdapter(monitor);
        const HRESULT flipHr =
            createFlipRenderTarget(hwnd, size, adapter.get(), adapter ? D3D_DRIVER_TYPE_UNKNOWN : D3D_DRIVER_TYPE_HARDWARE);
        if (FAILED(flipHr))
        {
            // The HWND render target also supports software and remote graphics configurations.
            wil::com_ptr_nothrow<ID2D1HwndRenderTarget> fallbackTarget;
            RETURN_IF_FAILED(
                _d2dFactory->CreateHwndRenderTarget(D2D1::RenderTargetProperties(), D2D1::HwndRenderTargetProperties(hwnd, size), fallbackTarget.put()));
            fallbackTarget->SetDpi(static_cast<float>(_dpi), static_cast<float>(_dpi));
            _renderTarget.attach(fallbackTarget.detach());
        }
        _renderMonitor = monitor;
        ++_kittyDeviceGeneration;
        if (_kittyDeviceGeneration == 0u)
        {
            ++_kittyDeviceGeneration;
        }
        const HRESULT hr = _renderTarget->CreateSolidColorBrush(DxUi::ColorFromArgb(_foregroundArgb), _foregroundBrush.put());
        if (FAILED(hr))
        {
            discardDeviceResources();
            return hr;
        }
        Debug::Perf::EmitValue(L"terminal.render.flip_presentation", _renderSwapChain ? 1u : 0u);
    }
    return S_OK;
}

HRESULT Terminal::resizeRenderTargetToClient() noexcept
{
    if (! _renderTarget)
    {
        return S_FALSE;
    }
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr)
    {
        return E_HANDLE;
    }
    RECT client{};
    if (GetClientRect(hwnd, &client) == FALSE)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }
    const D2D1_SIZE_U size =
        D2D1::SizeU(static_cast<UINT32>(std::max(0L, client.right - client.left)), static_cast<UINT32>(std::max(0L, client.bottom - client.top)));
    if (size.width == 0u || size.height == 0u)
    {
        return S_FALSE;
    }
    const D2D1_SIZE_U currentSize = _renderTarget->GetPixelSize();
    if (currentSize.width == size.width && currentSize.height == size.height)
    {
        return S_FALSE;
    }

    const auto startedAt = std::chrono::steady_clock::now();
    HRESULT hr           = S_OK;
    if (_renderSwapChain)
    {
        auto& target = *static_cast<ID2D1DeviceContext*>(_renderTarget.get());
        target.SetTarget(nullptr);
        _presentDeviceContext->ClearState();
        hr = _renderSwapChain->ResizeBuffers(0u, size.width, size.height, DXGI_FORMAT_UNKNOWN, 0u);
        if (SUCCEEDED(hr))
        {
            hr = BindTerminalSwapChainBuffer(*_renderSwapChain.get(), target, _dpi);
        }
        if (FAILED(hr))
        {
            // The old target is detached. Recover the whole presentation chain before drawing again.
            hr = D2DERR_RECREATE_TARGET;
        }
    }
    else
    {
        hr = static_cast<ID2D1HwndRenderTarget*>(_renderTarget.get())->Resize(size);
    }
    if (SUCCEEDED(hr))
    {
        ++_kittyResizeCount;
        _kittyResizeRetainedBitmapCount = 0u;
        _kittyResizeRetainedBitmapBytes = 0u;
        for (const auto& [imageKey, image] : _kittyImages)
        {
            static_cast<void>(imageKey);
            if (image.bitmap)
            {
                ++_kittyResizeRetainedBitmapCount;
                _kittyResizeRetainedBitmapBytes += image.bgra.size();
            }
        }
    }
    else if (hr == D2DERR_RECREATE_TARGET)
    {
        ++_kittyResizeRecreateCount;
    }
    Debug::Perf::EmitDurationUs(L"terminal.kitty.resize_us",
                                std::max<uint64_t>(1u, Debug::Perf::ElapsedUs(startedAt)),
                                _kittyResizeRetainedBitmapBytes,
                                _kittyResizeRetainedBitmapCount,
                                hr);
    return hr;
}

void Terminal::handleResize(HWND hwnd) noexcept
{
    RECT client{};
    GetClientRect(hwnd, &client);
    if ((client.right - client.left) <= 0 || (client.bottom - client.top) <= 0)
    {
        return;
    }
    if (resizeRenderTargetToClient() == D2DERR_RECREATE_TARGET)
    {
        _kittyRecreateTargetAfterFrame = true;
        static_cast<void>(recoverKittyDeviceAfterFrame(hwnd));
    }
    resizeTerminal();
    updateScrollbar();
    InvalidateRect(hwnd, nullptr, FALSE);
}

void Terminal::discardDeviceResources() noexcept
{
    if (const HWND hwnd = _windowHandle.load(std::memory_order_acquire); hwnd != nullptr)
    {
        KillTimer(hwnd, kKittyUploadRetryTimer);
    }
    _kittyNextUploadRetryAtTick = 0u;
    for (auto& [imageKey, image] : _kittyImages)
    {
        static_cast<void>(imageKey);
        image.bitmap.reset();
    }
    _foregroundBrush.reset();
    _renderTarget.reset();
    _renderSwapChain.reset();
    if (_presentDeviceContext)
    {
        _presentDeviceContext->ClearState();
        _presentDeviceContext->Flush();
        _presentDeviceContext.reset();
    }
    _presentAdapter.reset();
    _renderMonitor = nullptr;
    _overlayBoldTextFormat.reset();
    _overlayTextFormat.reset();
    _boldItalicTextFormat.reset();
    _italicTextFormat.reset();
    _boldTextFormat.reset();
    _textFormat.reset();
    _cellMetricsValid = false;
    // Force the next ensureTextResources() to walk the fallback chain again. The dismissal flag is
    // deliberately not cleared here: losing the D2D device is not a reason to re-nag the user.
    _resolvedFontFamily.clear();
    _iconGlyphCoverageProbed = false;
}

std::wstring Terminal::formatScreen() noexcept
{
    std::scoped_lock lock(_terminalMutex);
    if (! _diagnosticText.empty())
    {
        return _diagnosticText;
    }
    if (_formatter == nullptr)
    {
        return {};
    }
    size_t required           = 0u;
    const GhosttyResult query = _runtime.formatterFormatBuffer(_formatter, nullptr, 0u, &required);
    if (required == 0u)
    {
        return {};
    }
    const uint32_t limit = std::clamp(_config.maxFormattedBytes, kMinimumFormattedBytes, kMaximumFormattedBytes);
    if (query != GHOSTTY_OUT_OF_SPACE || required > limit)
    {
        return LoadStringResource(g_hInstance, IDS_TERMINAL_FORMAT_LIMIT);
    }
    std::vector<uint8_t> bytes(required);
    size_t written = 0u;
    if (_runtime.formatterFormatBuffer(_formatter, bytes.data(), bytes.size(), &written) != GHOSTTY_SUCCESS || written > bytes.size())
    {
        return LoadStringResource(g_hInstance, IDS_TERMINAL_FORMAT_ERROR);
    }
    return Common::Strings::Utf16FromUtf8ReplacingInvalid(std::string_view(reinterpret_cast<const char*>(bytes.data()), written));
}

bool Terminal::handleKittyImageQueryResult(KittyImageSnapshot& image, GhosttyResult result) noexcept
{
    if (result == GHOSTTY_SUCCESS)
    {
        return false;
    }
    image.state            = result == GHOSTTY_NO_VALUE ? KittyImageState::EnginePending : KittyImageState::Rejected;
    image.pendingRequestId = 0u;
    return true;
}

void Terminal::resetKittyPendingForStorageChange(KittyImageSnapshot& image) noexcept
{
    if (image.state == KittyImageState::ConversionPending || image.state == KittyImageState::EnginePending || image.state == KittyImageState::Rejected)
    {
        image.state            = KittyImageState::Missing;
        image.pendingRequestId = 0u;
    }
}

bool Terminal::needsKittyReplacementWork(const KittyImageSnapshot& image, uint64_t currentRequestId, bool retryDeferred) noexcept
{
    return image.state == KittyImageState::Missing || image.state == KittyImageState::EnginePending || retryDeferred ||
           (image.state == KittyImageState::ConversionPending && image.pendingRequestId != currentRequestId);
}

bool Terminal::isCurrentKittyConversionResult(const KittyImageSnapshot& image, uint64_t requestId) noexcept
{
    return image.state == KittyImageState::ConversionPending && image.pendingRequestId == requestId;
}

bool Terminal::captureKittyGraphicsLocked(TerminalKittyGenerationWork& work, std::vector<KittyPlacementSnapshot>& placements, bool& submitWork) noexcept
{
    struct VisibleImage final
    {
        KittyImageKey key{};
        GhosttyKittyGraphicsImage image = nullptr;
    };

    work = {};
    placements.clear();
    submitWork                          = false;
    _kittyCaptureSourceBytes            = 0u;
    _kittyCapturePinnedBytes            = 0u;
    _kittyCaptureEnginePlacementBytes   = 0u;
    _kittyCaptureEnginePlacementCount   = 0u;
    _kittyCaptureTotalPlacements        = 0u;
    _kittyCaptureVisiblePlacements      = 0u;
    _kittyCaptureOffscreenPlacements    = 0u;
    _kittyCaptureVirtualPlacements      = 0u;
    _kittyCaptureVisibleImageKeys       = 0u;
    _kittyCaptureMissingImageKeys       = 0u;
    _kittyCaptureEnginePendingImageKeys = 0u;
    _kittyCaptureDeferredImageKeys      = 0u;
    _kittyCaptureRejectedImageKeys      = 0u;
    if (_ghosttyTerminal == nullptr || _kittyPlacementIterator == nullptr)
    {
        return true;
    }

    GhosttyKittyGraphics graphics = nullptr;
    uint64_t storageGeneration    = 0u;
    if (_runtime.terminalGet(_ghosttyTerminal, GHOSTTY_TERMINAL_DATA_KITTY_GRAPHICS, &graphics) != GHOSTTY_SUCCESS || graphics == nullptr ||
        _runtime.kittyGraphicsGet(graphics, GHOSTTY_KITTY_GRAPHICS_DATA_GENERATION, &storageGeneration) != GHOSTTY_SUCCESS)
    {
        return false;
    }
    work.storageGeneration = storageGeneration;
    if (storageGeneration == 0u)
    {
        return true;
    }
    size_t placementCountLimit = 0u;
    size_t placementBytesLimit = 0u;
    if (_runtime.kittyGraphicsGet(graphics, GHOSTTY_KITTY_GRAPHICS_DATA_PLACEMENT_COUNT, &_kittyCaptureEnginePlacementCount) != GHOSTTY_SUCCESS ||
        _runtime.kittyGraphicsGet(graphics, GHOSTTY_KITTY_GRAPHICS_DATA_PLACEMENT_ALLOCATED_BYTES, &_kittyCaptureEnginePlacementBytes) != GHOSTTY_SUCCESS ||
        _runtime.kittyGraphicsGet(graphics, GHOSTTY_KITTY_GRAPHICS_DATA_PLACEMENT_COUNT_LIMIT, &placementCountLimit) != GHOSTTY_SUCCESS ||
        _runtime.kittyGraphicsGet(graphics, GHOSTTY_KITTY_GRAPHICS_DATA_PLACEMENT_BYTES_LIMIT, &placementBytesLimit) != GHOSTTY_SUCCESS ||
        _kittyCaptureEnginePlacementCount > kMaximumKittyPlacements || _kittyCaptureEnginePlacementBytes > kMaximumKittyPlacementBytes ||
        placementCountLimit != kMaximumKittyPlacements || placementBytesLimit != kMaximumKittyPlacementBytes)
    {
        return false;
    }
    if (_runtime.kittyGraphicsGet(graphics, GHOSTTY_KITTY_GRAPHICS_DATA_PLACEMENT_ITERATOR, &_kittyPlacementIterator) != GHOSTTY_SUCCESS)
    {
        return false;
    }

    const bool storageGenerationChanged = storageGeneration != _kittyTargetStorageGeneration;
    if (storageGenerationChanged)
    {
        _kittyPipeline.Invalidate(++_kittyRequestId);
        _kittyTargetStorageGeneration = storageGeneration;
        for (auto& [imageKey, image] : _kittyImages)
        {
            static_cast<void>(imageKey);
            resetKittyPendingForStorageChange(image);
        }
    }

    ++_kittyCacheEpoch;
    if (_kittyCacheEpoch == 0u)
    {
        _kittyCacheEpoch = 1u;
        for (auto& [imageKey, image] : _kittyImages)
        {
            static_cast<void>(imageKey);
            image.lastVisibleEpoch = 0u;
        }
    }

    std::vector<VisibleImage> visibleImages;
    visibleImages.reserve(std::min(_kittyCaptureEnginePlacementCount, kMaximumKittyPlacements));
    placements.reserve(std::min(_kittyCaptureEnginePlacementCount, kMaximumKittyPlacements));
    while (_runtime.kittyPlacementNext(_kittyPlacementIterator))
    {
        ++_kittyCaptureTotalPlacements;
        if (_kittyCaptureTotalPlacements > kMaximumKittyPlacements)
        {
            return false;
        }
        uint32_t imageId = 0u;
        uint32_t xOffset = 0u;
        uint32_t yOffset = 0u;
        int32_t z        = 0;
        bool isVirtual   = false;
        if (_runtime.kittyPlacementGet(_kittyPlacementIterator, GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_IMAGE_ID, &imageId) != GHOSTTY_SUCCESS ||
            _runtime.kittyPlacementGet(_kittyPlacementIterator, GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_IS_VIRTUAL, &isVirtual) != GHOSTTY_SUCCESS ||
            _runtime.kittyPlacementGet(_kittyPlacementIterator, GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_X_OFFSET, &xOffset) != GHOSTTY_SUCCESS ||
            _runtime.kittyPlacementGet(_kittyPlacementIterator, GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_Y_OFFSET, &yOffset) != GHOSTTY_SUCCESS ||
            _runtime.kittyPlacementGet(_kittyPlacementIterator, GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_Z, &z) != GHOSTTY_SUCCESS || isVirtual)
        {
            if (isVirtual)
            {
                ++_kittyCaptureVirtualPlacements;
            }
            continue;
        }

        const GhosttyKittyGraphicsImage image = _runtime.kittyGraphicsImage(graphics, imageId);
        if (image == nullptr)
        {
            continue;
        }
        GhosttyKittyGraphicsPlacementRenderInfo renderInfo{};
        renderInfo.size = sizeof(renderInfo);
        if (_runtime.kittyPlacementRenderInfo(_kittyPlacementIterator, image, _ghosttyTerminal, &renderInfo) != GHOSTTY_SUCCESS)
        {
            continue;
        }
        if (! renderInfo.viewport_visible)
        {
            ++_kittyCaptureOffscreenPlacements;
            continue;
        }
        if (renderInfo.pixel_width == 0u || renderInfo.pixel_height == 0u || renderInfo.source_width == 0u || renderInfo.source_height == 0u)
        {
            continue;
        }

        uint64_t imageGeneration = 0u;
        if (_runtime.kittyGraphicsImageGet(image, GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_GENERATION, &imageGeneration) != GHOSTTY_SUCCESS || imageGeneration == 0u)
        {
            continue;
        }

        const KittyImageKey imageKey{imageId, imageGeneration};
        auto [snapshotIterator, inserted] = _kittyImages.try_emplace(imageKey);
        KittyImageSnapshot& snapshot      = snapshotIterator->second;
        if (inserted)
        {
            snapshot.graphics = graphics;
            for (auto imageIterator = _kittyImages.begin(); imageIterator != _kittyImages.end();)
            {
                if (imageIterator->first.imageId != imageId || imageIterator == snapshotIterator)
                {
                    ++imageIterator;
                    continue;
                }
                KittyImageSnapshot& previous = imageIterator->second;
                if (snapshot.fallbackGeneration == 0u && previous.graphics == graphics && previous.state == KittyImageState::Ready)
                {
                    snapshot.fallbackGeneration = imageIterator->first.imageGeneration;
                    ++imageIterator;
                    continue;
                }
                _kittyCachedBytes -= std::min(_kittyCachedBytes, previous.bgra.size());
                imageIterator = _kittyImages.erase(imageIterator);
                ++_kittySupersededImageCount;
            }
        }
        if (snapshot.lastVisibleEpoch != _kittyCacheEpoch)
        {
            snapshot.lastVisibleEpoch = _kittyCacheEpoch;
            visibleImages.push_back(VisibleImage{imageKey, image});
            if (const auto fallback = _kittyImages.find(KittyImageKey{imageId, snapshot.fallbackGeneration}); fallback != _kittyImages.end())
            {
                fallback->second.lastVisibleEpoch = _kittyCacheEpoch;
            }
        }

        KittyPlacementSnapshot placement{};
        placement.imageKey      = imageKey;
        placement.renderInfo    = renderInfo;
        placement.xOffsetPixels = xOffset;
        placement.yOffsetPixels = yOffset;
        placement.z             = z;
        placements.push_back(placement);
    }

    _kittyCaptureVisiblePlacements = placements.size();
    _kittyCaptureVisibleImageKeys  = visibleImages.size();
    if (storageGenerationChanged)
    {
        for (auto imageIterator = _kittyImages.begin(); imageIterator != _kittyImages.end();)
        {
            if (imageIterator->second.lastVisibleEpoch == _kittyCacheEpoch)
            {
                ++imageIterator;
                continue;
            }
            _kittyCachedBytes -= std::min(_kittyCachedBytes, imageIterator->second.bgra.size());
            imageIterator = _kittyImages.erase(imageIterator);
            ++_kittyRemovedImageCount;
        }
    }

    for (const VisibleImage& visible : visibleImages)
    {
        const KittyImageSnapshot& snapshot = _kittyImages.find(visible.key)->second;
        if (snapshot.state == KittyImageState::Ready)
        {
            _kittyCapturePinnedBytes += snapshot.bgra.size();
        }
    }

    const auto retryDeferred = [this, visibleKeyCount = visibleImages.size()](const KittyImageSnapshot& image) noexcept
    {
        return image.state == KittyImageState::Deferred &&
               (_kittyCapturePinnedBytes < image.deferredPinnedBytes || visibleKeyCount < image.deferredVisibleKeyCount);
    };
    const bool needsReplacementWork = std::ranges::any_of(visibleImages,
                                                          [this, &retryDeferred](const VisibleImage& visible) noexcept
    {
        const KittyImageSnapshot& image = _kittyImages.find(visible.key)->second;
        return needsKittyReplacementWork(image, _kittyRequestId, retryDeferred(image));
    });

    size_t totalSourceBytes    = 0u;
    size_t totalConvertedBytes = 0u;
    if (needsReplacementWork)
    {
        const size_t availableConvertedBytes =
            TerminalKittyImagePipeline::MaximumConvertedBytes - std::min(_kittyCapturePinnedBytes, TerminalKittyImagePipeline::MaximumConvertedBytes);
        for (const VisibleImage& visible : visibleImages)
        {
            KittyImageSnapshot& snapshot = _kittyImages.find(visible.key)->second;
            if (snapshot.state == KittyImageState::Ready || snapshot.state == KittyImageState::Rejected ||
                (snapshot.state == KittyImageState::Deferred && ! retryDeferred(snapshot)))
            {
                continue;
            }

            uint32_t width                 = 0u;
            uint32_t height                = 0u;
            size_t expectedLength          = 0u;
            GhosttyKittyImageFormat format = GHOSTTY_KITTY_IMAGE_FORMAT_MAX_VALUE;
            constexpr std::array keys{
                GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_WIDTH,
                GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_HEIGHT,
                GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_FORMAT,
                GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_EXPECTED_LEN,
            };
            std::array<void*, keys.size()> values{&width, &height, &format, &expectedLength};
            size_t fieldsWritten = 0u;
            if (_runtime.kittyGraphicsImageGetMulti(visible.image, keys.size(), keys.data(), values.data(), &fieldsWritten) != GHOSTTY_SUCCESS ||
                fieldsWritten != keys.size() || width == 0u || height == 0u)
            {
                snapshot.state            = KittyImageState::Rejected;
                snapshot.pendingRequestId = 0u;
                continue;
            }

            size_t sourceBytesPerPixel           = 0u;
            TerminalKittyPixelFormat pixelFormat = TerminalKittyPixelFormat::Rgba;
            switch (format)
            {
                case GHOSTTY_KITTY_IMAGE_FORMAT_RGB:
                    sourceBytesPerPixel = 3u;
                    pixelFormat         = TerminalKittyPixelFormat::Rgb;
                    break;
                case GHOSTTY_KITTY_IMAGE_FORMAT_RGBA:
                    sourceBytesPerPixel = 4u;
                    pixelFormat         = TerminalKittyPixelFormat::Rgba;
                    break;
                case GHOSTTY_KITTY_IMAGE_FORMAT_GRAY_ALPHA:
                    sourceBytesPerPixel = 2u;
                    pixelFormat         = TerminalKittyPixelFormat::GrayAlpha;
                    break;
                case GHOSTTY_KITTY_IMAGE_FORMAT_GRAY:
                    sourceBytesPerPixel = 1u;
                    pixelFormat         = TerminalKittyPixelFormat::Gray;
                    break;
                case GHOSTTY_KITTY_IMAGE_FORMAT_PNG:
                case GHOSTTY_KITTY_IMAGE_FORMAT_MAX_VALUE:
                    snapshot.state            = KittyImageState::Rejected;
                    snapshot.pendingRequestId = 0u;
                    continue;
            }

            const uint64_t pixelCount = static_cast<uint64_t>(width) * static_cast<uint64_t>(height);
            if (pixelCount > kMaximumKittyPixels)
            {
                snapshot.state            = KittyImageState::Rejected;
                snapshot.pendingRequestId = 0u;
                continue;
            }
            const uint64_t expectedSourceBytes = pixelCount * sourceBytesPerPixel;
            const uint64_t convertedBytes      = pixelCount * 4u;
            if (expectedSourceBytes != expectedLength || expectedSourceBytes > TerminalKittyImagePipeline::MaximumSourceBytes ||
                convertedBytes > TerminalKittyImagePipeline::MaximumConvertedBytes)
            {
                snapshot.state            = KittyImageState::Rejected;
                snapshot.pendingRequestId = 0u;
                continue;
            }
            GhosttyString pixels{};
            if (handleKittyImageQueryResult(snapshot, _runtime.kittyGraphicsImageGet(visible.image, GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_PIXELS, &pixels)))
            {
                continue;
            }
            if (pixels.ptr == nullptr || pixels.len != expectedLength)
            {
                snapshot.state            = KittyImageState::Rejected;
                snapshot.pendingRequestId = 0u;
                continue;
            }
            if (totalSourceBytes > TerminalKittyImagePipeline::MaximumSourceBytes - static_cast<size_t>(expectedSourceBytes) ||
                convertedBytes > availableConvertedBytes || totalConvertedBytes > availableConvertedBytes - static_cast<size_t>(convertedBytes))
            {
                snapshot.state                   = KittyImageState::Deferred;
                snapshot.pendingRequestId        = 0u;
                snapshot.deferredPinnedBytes     = _kittyCapturePinnedBytes;
                snapshot.deferredVisibleKeyCount = visibleImages.size();
                continue;
            }

            TerminalKittyImageWork imageWork{};
            imageWork.imageId         = visible.key.imageId;
            imageWork.width           = width;
            imageWork.height          = height;
            imageWork.imageGeneration = visible.key.imageGeneration;
            imageWork.format          = pixelFormat;
            imageWork.source.assign(pixels.ptr, pixels.ptr + pixels.len);
            totalSourceBytes += pixels.len;
            totalConvertedBytes += static_cast<size_t>(convertedBytes);
            work.images.push_back(std::move(imageWork));
        }
    }

    if (! work.images.empty())
    {
        work.requestId = ++_kittyRequestId;
        submitWork     = true;
        for (const TerminalKittyImageWork& imageWork : work.images)
        {
            const KittyImageKey key{imageWork.imageId, imageWork.imageGeneration};
            KittyImageSnapshot& snapshot = _kittyImages.find(key)->second;
            snapshot.state               = KittyImageState::ConversionPending;
            snapshot.pendingRequestId    = work.requestId;
        }
    }
    _kittyCaptureSourceBytes = totalSourceBytes;
    for (const VisibleImage& visible : visibleImages)
    {
        const KittyImageState state = _kittyImages.find(visible.key)->second.state;
        if (state == KittyImageState::Missing || state == KittyImageState::ConversionPending)
        {
            ++_kittyCaptureMissingImageKeys;
        }
        else if (state == KittyImageState::EnginePending)
        {
            ++_kittyCaptureEnginePendingImageKeys;
        }
        else if (state == KittyImageState::Deferred)
        {
            ++_kittyCaptureDeferredImageKeys;
        }
        else if (state == KittyImageState::Rejected)
        {
            ++_kittyCaptureRejectedImageKeys;
        }
    }
    return true;
}

void Terminal::consumeKittyReady() noexcept
{
    std::optional<TerminalKittyGenerationResult> result = _kittyPipeline.TakeReady(_kittyRequestId);
    if (! result.has_value() || result->storageGeneration != _kittyTargetStorageGeneration)
    {
        return;
    }
    Debug::Perf::EmitValue(L"terminal.kitty.converted_bytes", result->convertedBytes);

    std::vector<KittyImageKey> evictionCandidates;
    evictionCandidates.reserve(_kittyImages.size());
    for (const auto& [imageKey, image] : _kittyImages)
    {
        if (image.state == KittyImageState::Ready && image.lastVisibleEpoch != _kittyCacheEpoch)
        {
            evictionCandidates.push_back(imageKey);
        }
    }
    std::ranges::sort(evictionCandidates, [this](const KittyImageKey& left, const KittyImageKey& right) noexcept {
        return _kittyImages.find(left)->second.lastVisibleEpoch < _kittyImages.find(right)->second.lastVisibleEpoch;
    });
    size_t evictionIndex = 0u;
    for (TerminalKittyConvertedImage& converted : result->images)
    {
        const KittyImageKey imageKey{converted.imageId, converted.imageGeneration};
        const auto imageIterator = _kittyImages.find(imageKey);
        if (imageIterator == _kittyImages.end() || ! isCurrentKittyConversionResult(imageIterator->second, result->requestId))
        {
            continue;
        }
        KittyImageSnapshot& image  = imageIterator->second;
        const auto fallback        = _kittyImages.find(KittyImageKey{converted.imageId, image.fallbackGeneration});
        const size_t replacedBytes = fallback == _kittyImages.end() ? 0u : fallback->second.bgra.size();
        const auto availableBytes  = [&]() noexcept
        {
            return TerminalKittyImagePipeline::MaximumConvertedBytes -
                   std::min(_kittyCachedBytes - replacedBytes, TerminalKittyImagePipeline::MaximumConvertedBytes);
        };
        const size_t convertedBytes = converted.bgra.size();
        while (convertedBytes > availableBytes() && evictionIndex < evictionCandidates.size())
        {
            const KittyImageKey evictedKey = evictionCandidates[evictionIndex++];
            const auto evictedIterator     = _kittyImages.find(evictedKey);
            if (evictedIterator == _kittyImages.end() || evictedIterator == fallback)
            {
                continue;
            }
            const size_t evictedBytes = evictedIterator->second.bgra.size();
            _kittyCachedBytes -= std::min(_kittyCachedBytes, evictedBytes);
            _kittyEvictedBytes += evictedBytes;
            ++_kittyEvictedImageCount;
            _kittyImages.erase(evictedIterator);
        }

        if (convertedBytes > availableBytes())
        {
            image.state                   = KittyImageState::Deferred;
            image.pendingRequestId        = 0u;
            image.deferredPinnedBytes     = _kittyCapturePinnedBytes;
            image.deferredVisibleKeyCount = _kittyCaptureVisibleImageKeys;
            continue;
        }
        if (fallback != _kittyImages.end())
        {
            _kittyCachedBytes -= replacedBytes;
            _kittyImages.erase(fallback);
            ++_kittySupersededImageCount;
        }
        image.fallbackGeneration = 0u;
        image.width              = converted.width;
        image.height             = converted.height;
        image.bgra               = std::move(converted.bgra);
        image.bitmap.reset();
        image.uploadState            = KittyBitmapUploadState::Eligible;
        image.uploadHr               = S_OK;
        image.uploadRetryAtTick      = 0u;
        image.uploadDeviceGeneration = _kittyDeviceGeneration;
        image.uploadAttemptCount     = 0u;
        image.state                  = KittyImageState::Ready;
        image.pendingRequestId       = 0u;
        _kittyCachedBytes += image.bgra.size();
    }
}

void Terminal::requestKittyRepaint(HWND hwnd) noexcept
{
    if (hwnd != nullptr && InvalidateRect(hwnd, nullptr, FALSE) != FALSE)
    {
        ++_kittyRepaintRequestCount;
    }
}

void Terminal::armKittyUploadRetryTimer(ULONGLONG retryAtTick) noexcept
{
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr || (_kittyNextUploadRetryAtTick != 0u && _kittyNextUploadRetryAtTick <= retryAtTick))
    {
        return;
    }
    const ULONGLONG now           = GetTickCount64();
    const ULONGLONG remaining     = retryAtTick > now ? retryAtTick - now : 1u;
    const DWORD delayMilliseconds = static_cast<DWORD>(std::min<ULONGLONG>((std::numeric_limits<DWORD>::max)(), std::max<ULONGLONG>(1u, remaining)));
    _kittyNextUploadRetryAtTick   = retryAtTick;
    if (SetTimer(hwnd, kKittyUploadRetryTimer, delayMilliseconds, nullptr) == 0u)
    {
        _kittyNextUploadRetryAtTick = 0u;
        requestKittyRepaint(hwnd);
    }
}

void Terminal::scheduleKittyUploadRetry(KittyImageSnapshot& image, DWORD delayMilliseconds) noexcept
{
    image.uploadRetryAtTick = GetTickCount64() + delayMilliseconds;
    ++_kittyUploadRetryScheduleCount;
    armKittyUploadRetryTimer(image.uploadRetryAtTick);
}

Terminal::KittyBitmapUploadResult Terminal::ensureKittyBitmap(KittyImageSnapshot& image) noexcept
{
    if (image.bitmap)
    {
        return {KittyBitmapUploadDisposition::Ready, S_OK};
    }
    if (! _renderTarget || image.width == 0u || image.height == 0u || image.width > (std::numeric_limits<UINT32>::max)() / 4u ||
        image.bgra.size() != static_cast<size_t>(image.width) * image.height * 4u)
    {
        return {KittyBitmapUploadDisposition::InvalidInput, E_INVALIDARG};
    }
    if (image.uploadDeviceGeneration != _kittyDeviceGeneration)
    {
        image.uploadState            = KittyBitmapUploadState::Eligible;
        image.uploadHr               = S_OK;
        image.uploadRetryAtTick      = 0u;
        image.uploadDeviceGeneration = _kittyDeviceGeneration;
        image.uploadAttemptCount     = 0u;
    }
    if (image.uploadState == KittyBitmapUploadState::PermanentFailure)
    {
        return {KittyBitmapUploadDisposition::PermanentFailure, image.uploadHr};
    }
    if (image.uploadState == KittyBitmapUploadState::RecreatePending)
    {
        return {KittyBitmapUploadDisposition::RecreateTarget, image.uploadHr};
    }
    if (image.uploadState == KittyBitmapUploadState::RetryPending)
    {
        if (GetTickCount64() < image.uploadRetryAtTick)
        {
            armKittyUploadRetryTimer(image.uploadRetryAtTick);
            return {KittyBitmapUploadDisposition::DeferredBackoff, image.uploadHr};
        }
        image.uploadState = KittyBitmapUploadState::Eligible;
    }
    const size_t uploadBytes = image.bgra.size();
    if (_kittyFrameUploadCount >= kMaximumKittyUploadsPerFrame || uploadBytes > kMaximumKittyUploadBytesPerFrame - _kittyFrameUploadBytes)
    {
        _kittyUploadDeferred = true;
        return {KittyBitmapUploadDisposition::DeferredBudget, S_FALSE};
    }
    ++_kittyFrameUploadCount;
    _kittyFrameUploadBytes += uploadBytes;
    ++image.uploadAttemptCount;
    const D2D1_BITMAP_PROPERTIES properties =
        D2D1::BitmapProperties(D2D1::PixelFormat(DXGI_FORMAT_B8G8R8A8_UNORM, D2D1_ALPHA_MODE_PREMULTIPLIED), 96.0f, 96.0f);
    const auto startedAt = std::chrono::steady_clock::now();
    HRESULT hr           = S_OK;
#if defined(ENABLE_TESTS)
    if (! _debugKittyUploadFailures.empty())
    {
        hr = _debugKittyUploadFailures.front();
        _debugKittyUploadFailures.pop_front();
    }
    else
#endif
    {
        hr = _renderTarget->CreateBitmap(D2D1::SizeU(image.width, image.height), image.bgra.data(), image.width * 4u, properties, image.bitmap.put());
    }
    Debug::Perf::EmitDurationUs(L"terminal.kitty.upload_us", Debug::Perf::ElapsedUs(startedAt), uploadBytes, 1u, hr);
    image.uploadHr = hr;
    if (SUCCEEDED(hr))
    {
        image.uploadState       = KittyBitmapUploadState::Eligible;
        image.uploadRetryAtTick = 0u;
        return {KittyBitmapUploadDisposition::Uploaded, hr};
    }
    if (hr == D2DERR_RECREATE_TARGET)
    {
        image.uploadState              = KittyBitmapUploadState::RecreatePending;
        _kittyRecreateTargetAfterFrame = true;
        return {KittyBitmapUploadDisposition::RecreateTarget, hr};
    }
    if (IsTransientKittyUploadFailure(hr) && image.uploadAttemptCount < kMaximumKittyTransientUploadAttempts)
    {
        image.uploadState             = KittyBitmapUploadState::RetryPending;
        const DWORD delayMilliseconds = kInitialKittyUploadRetryDelayMilliseconds << ((image.uploadAttemptCount - 1u) * 2u);
        scheduleKittyUploadRetry(image, delayMilliseconds);
        return {KittyBitmapUploadDisposition::RetryScheduled, hr};
    }
    image.uploadState = KittyBitmapUploadState::PermanentFailure;
    ++_kittyStableUploadFailureCount;
    return {KittyBitmapUploadDisposition::PermanentFailure, hr};
}

bool Terminal::recoverKittyDeviceAfterFrame(HWND hwnd) noexcept
{
    if (! _kittyRecreateTargetAfterFrame)
    {
        return false;
    }
    _kittyRecreateTargetAfterFrame = false;
    discardDeviceResources();
    ++_kittyDeviceRecoveryCount;
    requestKittyRepaint(hwnd);
    return true;
}

void Terminal::drawKittyLayer(GhosttyImageLayer layer) noexcept
{
    constexpr int32_t belowBackgroundMaximum = (std::numeric_limits<int32_t>::min)() / 2;
    const float pixelToDip                   = 96.0f / static_cast<float>(std::max<UINT>(_dpi, 1u));
    for (const KittyPlacementSnapshot& placement : _kittyPlacements)
    {
        const bool matches = layer == GHOSTTY_IMAGE_LAYER_BELOW_BACKGROUND ? placement.z < belowBackgroundMaximum
                             : layer == GHOSTTY_IMAGE_LAYER_BELOW_TEXT     ? placement.z >= belowBackgroundMaximum && placement.z < 0
                                                                           : layer == GHOSTTY_IMAGE_LAYER_ABOVE_TEXT && placement.z >= 0;
        if (! matches)
        {
            continue;
        }
        ++_kittyFrameImageLookupCount;
        auto imageIterator = _kittyImages.find(placement.imageKey);
        if (imageIterator == _kittyImages.end())
        {
            continue;
        }
        if (imageIterator->second.state != KittyImageState::Ready && imageIterator->second.fallbackGeneration != 0u)
        {
            ++_kittyFrameImageLookupCount;
            imageIterator = _kittyImages.find(KittyImageKey{placement.imageKey.imageId, imageIterator->second.fallbackGeneration});
        }
        if (imageIterator == _kittyImages.end() || imageIterator->second.state != KittyImageState::Ready)
        {
            continue;
        }
        KittyImageSnapshot& image = imageIterator->second;
        const auto& info          = placement.renderInfo;
        if (info.source_x > image.width || info.source_width > image.width - info.source_x || info.source_y > image.height ||
            info.source_height > image.height - info.source_y)
        {
            continue;
        }
        const KittyBitmapUploadResult upload = ensureKittyBitmap(image);
        if (upload.disposition != KittyBitmapUploadDisposition::Ready && upload.disposition != KittyBitmapUploadDisposition::Uploaded)
        {
            continue;
        }
        const float left = static_cast<float>(info.viewport_col) * _cellWidthDip + static_cast<float>(placement.xOffsetPixels) * pixelToDip;
        const float top  = static_cast<float>(info.viewport_row) * _cellHeightDip + static_cast<float>(placement.yOffsetPixels) * pixelToDip;
        const D2D1_RECT_F destination =
            D2D1::RectF(left, top, left + static_cast<float>(info.pixel_width) * pixelToDip, top + static_cast<float>(info.pixel_height) * pixelToDip);
        const D2D1_RECT_F source = D2D1::RectF(static_cast<float>(info.source_x),
                                               static_cast<float>(info.source_y),
                                               static_cast<float>(info.source_x + info.source_width),
                                               static_cast<float>(info.source_y + info.source_height));
        _renderTarget->DrawBitmap(image.bitmap.get(), destination, 1.0f, D2D1_BITMAP_INTERPOLATION_MODE_LINEAR, source);
    }
}

bool Terminal::renderStructuredScreen(float widthDip, float heightDip) noexcept
{
    if (_renderState == nullptr || _renderRows == nullptr || _renderCells == nullptr)
    {
        return false;
    }

    TerminalKittyGenerationWork kittyWork;
    std::vector<KittyPlacementSnapshot> kittyPlacements;
    bool kittyCaptureReady           = false;
    bool submitKittyWork             = false;
    const auto kittyCaptureStartedAt = std::chrono::steady_clock::now();
    {
        std::scoped_lock lock(_terminalMutex);
        if (! _diagnosticText.empty() || _ghosttyTerminal == nullptr || _runtime.renderStateBeginUpdate(_renderState, _ghosttyTerminal) != GHOSTTY_SUCCESS)
        {
            return false;
        }
        kittyCaptureReady = captureKittyGraphicsLocked(kittyWork, kittyPlacements, submitKittyWork);
    }
    size_t kittySourceBytes = 0u;
    for (const TerminalKittyImageWork& image : kittyWork.images)
    {
        kittySourceBytes += image.source.size();
    }
    Debug::Perf::EmitDurationUs(L"terminal.kitty.capture_lock_us",
                                Debug::Perf::ElapsedUs(kittyCaptureStartedAt),
                                kittySourceBytes,
                                kittyPlacements.size(),
                                kittyCaptureReady ? S_OK : E_FAIL);
    if (_runtime.renderStateEndUpdate(_renderState) != GHOSTTY_SUCCESS)
    {
        return false;
    }

    if (! kittyCaptureReady)
    {
        _kittyPipeline.Invalidate(++_kittyRequestId);
        _kittyPlacements.clear();
        for (auto& [imageKey, image] : _kittyImages)
        {
            static_cast<void>(imageKey);
            if (image.state == KittyImageState::ConversionPending || image.state == KittyImageState::EnginePending)
            {
                image.state            = KittyImageState::Missing;
                image.pendingRequestId = 0u;
            }
        }
    }
    else if (kittyWork.storageGeneration == 0u)
    {
        if (_kittyTargetStorageGeneration != 0u)
        {
            _kittyPipeline.Invalidate(++_kittyRequestId);
        }
        _kittyTargetStorageGeneration = 0u;
        _kittyPlacements.clear();
        _kittyImages.clear();
        _kittyCachedBytes = 0u;
    }
    else
    {
        _kittyPlacements = std::move(kittyPlacements);
        if (submitKittyWork)
        {
            const uint64_t storageGeneration = kittyWork.storageGeneration;
            if (_kittyPipeline.Submit(std::move(kittyWork)))
            {
                _kittyTargetStorageGeneration = storageGeneration;
            }
            else
            {
                _kittyPipeline.Invalidate(_kittyRequestId);
                for (auto& [imageKey, image] : _kittyImages)
                {
                    static_cast<void>(imageKey);
                    if (image.state == KittyImageState::ConversionPending && image.pendingRequestId == _kittyRequestId)
                    {
                        image.state            = KittyImageState::Missing;
                        image.pendingRequestId = 0u;
                    }
                }
            }
        }
        consumeKittyReady();
    }
    const TerminalKittyPipelineStats kittyPipelineStats = _kittyPipeline.GetStats();
    Debug::Perf::EmitValue(L"terminal.kitty.placement_total_count", _kittyCaptureTotalPlacements);
    Debug::Perf::EmitValue(L"terminal.kitty.placement_visible_count", _kittyCaptureVisiblePlacements);
    Debug::Perf::EmitValue(L"terminal.kitty.placement_offscreen_count", _kittyCaptureOffscreenPlacements);
    Debug::Perf::EmitValue(L"terminal.kitty.placement_virtual_count", _kittyCaptureVirtualPlacements);
    Debug::Perf::EmitValue(L"terminal.kitty.visible_image_key_count", _kittyCaptureVisibleImageKeys);
    Debug::Perf::EmitValue(L"terminal.kitty.engine_placement_count", _kittyCaptureEnginePlacementCount);
    Debug::Perf::EmitValue(L"terminal.kitty.engine_placement_bytes", _kittyCaptureEnginePlacementBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.source_bytes", _kittyCaptureSourceBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.pipeline_active_source_bytes", kittyPipelineStats.activeSourceBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.pipeline_active_converted_bytes", kittyPipelineStats.activeConvertedBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.pipeline_ready_bytes", kittyPipelineStats.readyBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.cache_bytes", _kittyCachedBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.pinned_bytes", _kittyCapturePinnedBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.evicted_bytes", _kittyEvictedBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.evicted_image_count", _kittyEvictedImageCount);
    Debug::Perf::EmitValue(L"terminal.kitty.missing_image_key_count", _kittyCaptureMissingImageKeys);
    Debug::Perf::EmitValue(L"terminal.kitty.engine_pending_image_key_count", _kittyCaptureEnginePendingImageKeys);
    Debug::Perf::EmitValue(L"terminal.kitty.deferred_image_key_count", _kittyCaptureDeferredImageKeys);
    Debug::Perf::EmitValue(L"terminal.kitty.rejected_image_key_count", _kittyCaptureRejectedImageKeys);
    Debug::Perf::EmitValue(L"terminal.kitty.superseded_image_count", _kittySupersededImageCount);
    Debug::Perf::EmitValue(L"terminal.kitty.removed_image_count", _kittyRemovedImageCount);
    _kittyFrameUploadBytes         = 0u;
    _kittyFrameUploadCount         = 0u;
    _kittyFrameImageLookupCount    = 0u;
    _kittyUploadDeferred           = false;
    _kittyRecreateTargetAfterFrame = false;

    uint16_t columns = 0u;
    uint16_t rows    = 0u;
    if (_runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_COLS, &columns) != GHOSTTY_SUCCESS ||
        _runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_ROWS, &rows) != GHOSTTY_SUCCESS ||
        _runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_ROW_ITERATOR, &_renderRows) != GHOSTTY_SUCCESS)
    {
        return false;
    }

    drawKittyLayer(GHOSTTY_IMAGE_LAYER_BELOW_BACKGROUND);

    {
        const D2D1_ANTIALIAS_MODE previousAntialiasMode = _renderTarget->GetAntialiasMode();
        _renderTarget->SetAntialiasMode(D2D1_ANTIALIAS_MODE_ALIASED);
        const auto restoreAntialiasMode = wil::scope_exit([&]() noexcept { _renderTarget->SetAntialiasMode(previousAntialiasMode); });

        uint16_t backgroundRowIndex = 0u;
        while (backgroundRowIndex < rows && _runtime.renderRowIteratorNext(_renderRows))
        {
            if (_runtime.renderRowGet(_renderRows, GHOSTTY_RENDER_STATE_ROW_DATA_CELLS, &_renderCells) != GHOSTTY_SUCCESS)
            {
                ++backgroundRowIndex;
                continue;
            }
            uint16_t backgroundColumnIndex = 0u;
            while (backgroundColumnIndex < columns && _runtime.renderRowCellsNext(_renderCells))
            {
                GhosttyCell rawCell  = 0u;
                GhosttyCellWide wide = GHOSTTY_CELL_WIDE_NARROW;
                GhosttyStyle style{};
                bool selected   = false;
                bool hasStyling = false;
                GhosttyColorRgb background{};
                GhosttyColorRgb foreground{};
                static_cast<void>(_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_RAW, &rawCell));
                static_cast<void>(_runtime.cellGet(rawCell, GHOSTTY_CELL_DATA_WIDE, &wide));
                static_cast<void>(_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_SELECTED, &selected));
                static_cast<void>(_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_HAS_STYLING, &hasStyling));
                if (hasStyling)
                {
                    static_cast<void>(_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_STYLE, &style));
                }
                uint32_t backgroundArgb = _backgroundArgb;
                uint32_t foregroundArgb = _foregroundArgb;
                const bool explicitBackground =
                    _runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_BG_COLOR, &background) == GHOSTTY_SUCCESS;
                const bool explicitForeground =
                    _runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_FG_COLOR, &foreground) == GHOSTTY_SUCCESS;
                if (explicitBackground)
                {
                    backgroundArgb = ArgbFromGhostty(background);
                }
                if (explicitForeground)
                {
                    foregroundArgb = ArgbFromGhostty(foreground);
                }
                if ((style.flags & GHOSTTY_STYLE_FLAG_INVERSE) != 0u)
                {
                    std::swap(backgroundArgb, foregroundArgb);
                }
                if (selected)
                {
                    backgroundArgb = _selectionBackgroundArgb;
                }
                if (explicitBackground || selected || (style.flags & GHOSTTY_STYLE_FLAG_INVERSE) != 0u)
                {
                    const float left           = static_cast<float>(backgroundColumnIndex) * _cellWidthDip;
                    const float top            = static_cast<float>(backgroundRowIndex) * _cellHeightDip;
                    const float cellWidth      = wide == GHOSTTY_CELL_WIDE_WIDE ? _cellWidthDip * 2.0f : _cellWidthDip;
                    const D2D1_RECT_F cellRect = D2D1::RectF(left, top, std::min(widthDip, left + cellWidth), std::min(heightDip, top + _cellHeightDip));
                    _foregroundBrush->SetColor(DxUi::ColorFromArgb(backgroundArgb));
                    _renderTarget->FillRectangle(cellRect, _foregroundBrush.get());
                }
                ++backgroundColumnIndex;
            }
            ++backgroundRowIndex;
        }
    }
    drawKittyLayer(GHOSTTY_IMAGE_LAYER_BELOW_TEXT);
    if (_runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_ROW_ITERATOR, &_renderRows) != GHOSTTY_SUCCESS)
    {
        return false;
    }

    uint16_t rowIndex = 0u;
    while (rowIndex < rows && _runtime.renderRowIteratorNext(_renderRows))
    {
        if (_runtime.renderRowGet(_renderRows, GHOSTTY_RENDER_STATE_ROW_DATA_CELLS, &_renderCells) != GHOSTTY_SUCCESS)
        {
            ++rowIndex;
            continue;
        }

        uint16_t columnIndex = 0u;
        while (columnIndex < columns && _runtime.renderRowCellsNext(_renderCells))
        {
            GhosttyCell rawCell  = 0u;
            GhosttyCellWide wide = GHOSTTY_CELL_WIDE_NARROW;
            GhosttyStyle style{};
            bool selected   = false;
            bool hasStyling = false;
            bool hyperlink  = false;
            GhosttyColorRgb background{};
            GhosttyColorRgb foreground{};

            static_cast<void>(_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_RAW, &rawCell));
            static_cast<void>(_runtime.cellGet(rawCell, GHOSTTY_CELL_DATA_WIDE, &wide));
            static_cast<void>(_runtime.cellGet(rawCell, GHOSTTY_CELL_DATA_HAS_HYPERLINK, &hyperlink));
            static_cast<void>(_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_SELECTED, &selected));
            static_cast<void>(_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_HAS_STYLING, &hasStyling));
            if (hasStyling)
            {
                static_cast<void>(_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_STYLE, &style));
            }

            uint32_t backgroundArgb = _backgroundArgb;
            uint32_t foregroundArgb = hyperlink ? _hyperlinkArgb : _foregroundArgb;
            const bool explicitBackground =
                _runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_BG_COLOR, &background) == GHOSTTY_SUCCESS;
            const bool explicitForeground =
                _runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_FG_COLOR, &foreground) == GHOSTTY_SUCCESS;
            if (explicitBackground)
            {
                backgroundArgb = ArgbFromGhostty(background);
            }
            if (explicitForeground)
            {
                foregroundArgb = ArgbFromGhostty(foreground);
            }
            if ((style.flags & GHOSTTY_STYLE_FLAG_INVERSE) != 0u)
            {
                std::swap(backgroundArgb, foregroundArgb);
            }
            if (selected)
            {
                backgroundArgb = _selectionBackgroundArgb;
                foregroundArgb = _selectionForegroundArgb;
            }
            if ((style.flags & GHOSTTY_STYLE_FLAG_FAINT) != 0u)
            {
                foregroundArgb = WithAlpha(foregroundArgb, 0x8Fu);
            }

            const float left           = static_cast<float>(columnIndex) * _cellWidthDip;
            const float top            = static_cast<float>(rowIndex) * _cellHeightDip;
            const float cellWidth      = wide == GHOSTTY_CELL_WIDE_WIDE ? _cellWidthDip * 2.0f : _cellWidthDip;
            const D2D1_RECT_F cellRect = D2D1::RectF(left, top, std::min(widthDip, left + cellWidth), std::min(heightDip, top + _cellHeightDip));
            if (wide != GHOSTTY_CELL_WIDE_SPACER_TAIL && wide != GHOSTTY_CELL_WIDE_SPACER_HEAD && ! (style.flags & GHOSTTY_STYLE_FLAG_INVISIBLE) != 0u)
            {
                std::array<uint8_t, 256u> graphemeBytes{};
                GhosttyBuffer grapheme{graphemeBytes.data(), graphemeBytes.size(), 0u};
                if (_runtime.renderRowCellsGet(_renderCells, GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_GRAPHEMES_UTF8, &grapheme) == GHOSTTY_SUCCESS &&
                    grapheme.len != 0u)
                {
                    const std::wstring text =
                        Common::Strings::Utf16FromUtf8ReplacingInvalid(std::string_view(reinterpret_cast<const char*>(grapheme.ptr), grapheme.len));
                    // One scan per frame at most: the flag latches on the first private-use cell, so
                    // the common all-ASCII screen pays a single boolean test per cell.
                    if (! _iconGlyphRequested && ContainsPrivateUseCodepoint(text))
                    {
                        noteIconGlyphRequested();
                    }
                    IDWriteTextFormat* textFormat = _textFormat.get();
                    if ((style.flags & GHOSTTY_STYLE_FLAG_BOLD) != 0u && (style.flags & GHOSTTY_STYLE_FLAG_ITALIC) != 0u)
                    {
                        textFormat = _boldItalicTextFormat.get();
                    }
                    else if ((style.flags & GHOSTTY_STYLE_FLAG_BOLD) != 0u)
                    {
                        textFormat = _boldTextFormat.get();
                    }
                    else if ((style.flags & GHOSTTY_STYLE_FLAG_ITALIC) != 0u)
                    {
                        textFormat = _italicTextFormat.get();
                    }
                    _foregroundBrush->SetColor(DxUi::ColorFromArgb(foregroundArgb));
                    _renderTarget->DrawTextW(
                        text.data(), static_cast<UINT32>(text.size()), textFormat, cellRect, _foregroundBrush.get(), D2D1_DRAW_TEXT_OPTIONS_CLIP);
                }
            }

            _foregroundBrush->SetColor(DxUi::ColorFromArgb(foregroundArgb));
            const float lineWidth = std::max(1.0f, 96.0f / static_cast<float>(std::max<UINT>(_dpi, 1u)));
            if (GHOSTTY_STYLE_UNDERLINE(style) != GHOSTTY_SGR_UNDERLINE_NONE || hyperlink)
            {
                const float y = std::max(cellRect.top, cellRect.bottom - lineWidth);
                _renderTarget->DrawLine(D2D1::Point2F(cellRect.left, y), D2D1::Point2F(cellRect.right, y), _foregroundBrush.get(), lineWidth);
            }
            if ((style.flags & GHOSTTY_STYLE_FLAG_STRIKETHROUGH) != 0u)
            {
                const float y = cellRect.top + (cellRect.bottom - cellRect.top) * 0.52f;
                _renderTarget->DrawLine(D2D1::Point2F(cellRect.left, y), D2D1::Point2F(cellRect.right, y), _foregroundBrush.get(), lineWidth);
            }
            if ((style.flags & GHOSTTY_STYLE_FLAG_OVERLINE) != 0u)
            {
                _renderTarget->DrawLine(
                    D2D1::Point2F(cellRect.left, cellRect.top), D2D1::Point2F(cellRect.right, cellRect.top), _foregroundBrush.get(), lineWidth);
            }
            ++columnIndex;
        }
        ++rowIndex;
    }

    bool cursorVisible             = false;
    bool cursorInViewport          = false;
    uint16_t cursorX               = 0u;
    uint16_t cursorY               = 0u;
    GhosttyCursorStyle cursorStyle = GHOSTTY_CURSOR_STYLE_BLOCK;
    if (_runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_CURSOR_VISIBLE, &cursorVisible) == GHOSTTY_SUCCESS &&
        _runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_HAS_VALUE, &cursorInViewport) == GHOSTTY_SUCCESS && cursorVisible &&
        cursorInViewport && _runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_X, &cursorX) == GHOSTTY_SUCCESS &&
        _runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_Y, &cursorY) == GHOSTTY_SUCCESS)
    {
        static_cast<void>(_runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_CURSOR_VISUAL_STYLE, &cursorStyle));
        const float left       = static_cast<float>(cursorX) * _cellWidthDip;
        const float top        = static_cast<float>(cursorY) * _cellHeightDip;
        D2D1_RECT_F cursorRect = D2D1::RectF(left, top, left + _cellWidthDip, top + _cellHeightDip);
        switch (cursorStyle)
        {
            case GHOSTTY_CURSOR_STYLE_BAR: cursorRect.right = cursorRect.left + std::max(1.0f, _cellWidthDip * 0.16f); break;
            case GHOSTTY_CURSOR_STYLE_UNDERLINE: cursorRect.top = cursorRect.bottom - std::max(1.0f, _cellHeightDip * 0.12f); break;
            case GHOSTTY_CURSOR_STYLE_BLOCK_HOLLOW:
            case GHOSTTY_CURSOR_STYLE_BLOCK:
            case GHOSTTY_CURSOR_STYLE_MAX_VALUE: break;
        }
        _foregroundBrush->SetColor(DxUi::ColorFromArgb(WithAlpha(_cursorArgb, 0xB0u)));
        if (cursorStyle == GHOSTTY_CURSOR_STYLE_BLOCK_HOLLOW || GetFocus() != _windowHandle.load(std::memory_order_acquire))
        {
            _renderTarget->DrawRectangle(cursorRect, _foregroundBrush.get());
        }
        else
        {
            _renderTarget->FillRectangle(cursorRect, _foregroundBrush.get());
        }
    }
    if (! _imeComposition.empty() && cursorInViewport)
    {
        const float left           = static_cast<float>(cursorX) * _cellWidthDip;
        const float top            = static_cast<float>(cursorY) * _cellHeightDip;
        const float requestedWidth = static_cast<float>(_imeComposition.size()) * _cellWidthDip;
        const D2D1_RECT_F compositionRect =
            D2D1::RectF(left, top, std::min(widthDip, left + std::max(_cellWidthDip, requestedWidth)), std::min(heightDip, top + _cellHeightDip));
        _foregroundBrush->SetColor(DxUi::ColorFromArgb(_foregroundArgb));
        _renderTarget->DrawTextW(_imeComposition.data(),
                                 static_cast<UINT32>(std::min<size_t>(_imeComposition.size(), (std::numeric_limits<UINT32>::max)())),
                                 _textFormat.get(),
                                 compositionRect,
                                 _foregroundBrush.get(),
                                 D2D1_DRAW_TEXT_OPTIONS_CLIP);
        const float underlineY = std::max(compositionRect.top, compositionRect.bottom - 1.0f);
        _renderTarget->DrawLine(
            D2D1::Point2F(compositionRect.left, underlineY), D2D1::Point2F(compositionRect.right, underlineY), _foregroundBrush.get(), 1.0f);
    }
    drawKittyLayer(GHOSTTY_IMAGE_LAYER_ABOVE_TEXT);
    return true;
}

void Terminal::clearRenderDirtyState() noexcept
{
    if (_renderState == nullptr || _renderRows == nullptr ||
        _runtime.renderStateGet(_renderState, GHOSTTY_RENDER_STATE_DATA_ROW_ITERATOR, &_renderRows) != GHOSTTY_SUCCESS)
    {
        return;
    }
    const bool clean = false;
    while (_runtime.renderRowIteratorNext(_renderRows))
    {
        static_cast<void>(_runtime.renderRowSet(_renderRows, GHOSTTY_RENDER_STATE_ROW_OPT_DIRTY, &clean));
    }
    const GhosttyRenderStateDirty dirty = GHOSTTY_RENDER_STATE_DIRTY_FALSE;
    static_cast<void>(_runtime.renderStateSet(_renderState, GHOSTTY_RENDER_STATE_OPT_DIRTY, &dirty));
}

void Terminal::publishAccessibilitySnapshot() noexcept
{
    if (! _accessibility)
    {
        return;
    }
    const HWND hwnd   = _windowHandle.load(std::memory_order_acquire);
    std::wstring text = formatScreen();
    if (fontNoticeVisible())
    {
        if (! text.empty())
        {
            text.append(L"\r\n");
        }
        text.append(fontNoticeText());
    }
    if (std::wstring confirmation = confirmationAccessibilityText(); ! confirmation.empty())
    {
        if (! text.empty())
        {
            text.append(L"\r\n");
        }
        text.append(confirmation);
    }
    if (std::wstring surface = commandSurfaceAccessibilityText(); ! surface.empty())
    {
        if (! text.empty())
        {
            text.append(L"\r\n");
        }
        text.append(surface);
    }
    _accessibility->Publish(std::move(text), hwnd != nullptr && GetFocus() == hwnd);
}

HRESULT Terminal::endRenderFrame() noexcept
{
    HRESULT hr = _renderTarget->EndDraw();
    if (hr == S_OK && _renderSwapChain)
    {
        // Submit the complete frame and let DXGI coalesce older queued frames.
        hr = _renderSwapChain->Present(0u, 0u);
    }
    return DxUi::IsDeviceLossHResult(hr) ? D2DERR_RECREATE_TARGET : hr;
}

HRESULT Terminal::render() noexcept
{
    Debug::Perf::Scope renderPerf(L"terminal.render.frame_us");
    renderPerf.SetValue0(_columns);
    renderPerf.SetValue1(_rows);
    const auto frameStartedAt   = std::chrono::steady_clock::now();
    _kittyFrameUploadBytes      = 0u;
    _kittyFrameUploadCount      = 0u;
    _kittyFrameImageLookupCount = 0u;
    _kittyUploadDeferred        = false;
    PAINTSTRUCT paint{};
    const HWND hwnd = _windowHandle.load(std::memory_order_acquire);
    if (hwnd == nullptr)
    {
        return E_HANDLE;
    }
    const bool paneFocused = GetFocus() == hwnd;
    renderPerf.SetDetail(paneFocused ? L"focused" : L"unfocused");
    const wil::unique_hdc_paint paintDc = wil::BeginPaint(hwnd, &paint);
    const HRESULT resourcesHr           = ensureDeviceResources();
    if (resourcesHr != S_OK)
    {
        renderPerf.SetHr(resourcesHr);
        return resourcesHr;
    }

    const HRESULT resizeHr = resizeRenderTargetToClient();
    if (resizeHr == D2DERR_RECREATE_TARGET)
    {
        _kittyRecreateTargetAfterFrame = true;
        static_cast<void>(recoverKittyDeviceAfterFrame(hwnd));
        renderPerf.SetHr(resizeHr);
        return resizeHr;
    }
    if (FAILED(resizeHr))
    {
        renderPerf.SetHr(resizeHr);
        return resizeHr;
    }
    RECT client{};
    GetClientRect(hwnd, &client);
    const D2D1_SIZE_U size =
        D2D1::SizeU(static_cast<UINT32>(std::max(0L, client.right - client.left)), static_cast<UINT32>(std::max(0L, client.bottom - client.top)));
    if (size.width == 0u || size.height == 0u)
    {
        return S_FALSE;
    }

    _renderTarget->BeginDraw();
    _renderTarget->Clear(DxUi::ColorFromArgb(_backgroundArgb));
    _foregroundBrush->SetColor(DxUi::ColorFromArgb(_foregroundArgb));
    const float widthDip  = static_cast<float>(size.width) * 96.0f / static_cast<float>(std::max<UINT>(_dpi, 1u));
    const float heightDip = static_cast<float>(size.height) * 96.0f / static_cast<float>(std::max<UINT>(_dpi, 1u));
    const bool structured = renderStructuredScreen(widthDip, heightDip);
    if (! structured)
    {
        const std::wstring text = formatScreen();
        _renderTarget->DrawTextW(text.data(),
                                 static_cast<UINT32>(std::min<size_t>(text.size(), (std::numeric_limits<UINT32>::max)())),
                                 _textFormat.get(),
                                 D2D1::RectF(4.0f, 2.0f, std::max(4.0f, widthDip - 4.0f), std::max(2.0f, heightDip - 2.0f)),
                                 _foregroundBrush.get(),
                                 D2D1_DRAW_TEXT_OPTIONS_CLIP);
    }
    drawFontNotice(widthDip, heightDip);
    drawCommandSurface(widthDip, heightDip);
    drawConfirmation(widthDip, heightDip);
    drawInactivePaneOverlay(widthDip, heightDip, paneFocused);
    const HRESULT drawHr = endRenderFrame();
    if (drawHr == D2DERR_RECREATE_TARGET)
    {
        _kittyRecreateTargetAfterFrame = true;
    }
    const bool recoveredDevice = recoverKittyDeviceAfterFrame(hwnd);
    const HRESULT frameHr     = recoveredDevice ? D2DERR_RECREATE_TARGET : drawHr;
    renderPerf.SetHr(frameHr);
    if (frameHr == S_OK && structured)
    {
        clearRenderDirtyState();
    }
    Debug::Perf::EmitDurationUs(L"terminal.frame_total_us", Debug::Perf::ElapsedUs(frameStartedAt), _kittyFrameUploadBytes, _kittyFrameUploadCount, frameHr);
    Debug::Perf::EmitValue(L"terminal.kitty.image_lookup_count", _kittyFrameImageLookupCount);
    Debug::Perf::EmitValue(L"terminal.kitty.frame_upload_bytes", _kittyFrameUploadBytes);
    Debug::Perf::EmitValue(L"terminal.kitty.frame_upload_count", _kittyFrameUploadCount);
    if (frameHr == S_OK)
    {
        const int64_t nowNs    = SteadyTimestampNs();
        const int64_t inputNs  = _lastInputTimestampNs.exchange(0, std::memory_order_acq_rel);
        const int64_t outputNs = _lastOutputTimestampNs.exchange(0, std::memory_order_acq_rel);
        if (inputNs > 0 && nowNs >= inputNs)
        {
            Debug::Perf::EmitDurationUs(L"terminal.input_to_frame_us", static_cast<uint64_t>(nowNs - inputNs) / 1000u);
        }
        if (outputNs > 0 && nowNs >= outputNs)
        {
            Debug::Perf::EmitDurationUs(L"terminal.output_to_frame_us", static_cast<uint64_t>(nowNs - outputNs) / 1000u);
        }
    }
    if (frameHr == S_OK && _kittyUploadDeferred)
    {
        requestKittyRepaint(hwnd);
    }
    return frameHr;
}

void Terminal::drawInactivePaneOverlay(float widthDip, float heightDip, bool paneFocused) noexcept
{
    const float overlayAlpha = Common::PaneVisualState::ResolveInactiveContentOverlayAlpha(paneFocused, _themeHighContrast);
    if (overlayAlpha <= 0.0f || ! _renderTarget || ! _foregroundBrush)
    {
        return;
    }

    D2D1_COLOR_F overlayColor = DxUi::ColorFromArgb(_backgroundArgb);
    overlayColor.a            = overlayAlpha;
    _foregroundBrush->SetColor(overlayColor);
    _renderTarget->FillRectangle(D2D1::RectF(0.0f, 0.0f, widthDip, heightDip), _foregroundBrush.get());
}
