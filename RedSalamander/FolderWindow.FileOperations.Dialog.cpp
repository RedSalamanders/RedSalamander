#include "FolderWindow.FileOperationsInternal.h"
#include "WindowActivation.h"

#include "FolderWindow.FileOperations.Popup.h"

#include <algorithm>
#include <chrono>

namespace
{
[[nodiscard]] uint64_t PerfNowUs() noexcept
{
    return static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::microseconds>(std::chrono::steady_clock::now().time_since_epoch()).count());
}

[[nodiscard]] uint64_t PerfElapsedUs(uint64_t startUs) noexcept
{
    const uint64_t nowUs = PerfNowUs();
    return (nowUs >= startUs) ? (nowUs - startUs) : 0u;
}
} // namespace

void FolderWindow::FileOperationState::EnsurePopupVisible(PopupRevealReason reason) noexcept
{
    const bool forceExistingPopupVisible = reason != PopupRevealReason::RoutineTask && reason != PopupRevealReason::InformationalTask;
    const uint64_t startedUs             = PerfNowUs();
    HWND ownerWindow                     = _owner.GetHwnd();
    if (ownerWindow)
    {
        HWND rootWindow = GetAncestor(ownerWindow, GA_ROOT);
        if (rootWindow)
        {
            ownerWindow = rootWindow;
        }
    }

    if (! ownerWindow)
    {
        ownerWindow = GetParent(_owner.GetHwnd());
        if (! ownerWindow)
        {
            ownerWindow = _owner.GetHwnd();
        }
    }

    HWND existingPopup = nullptr;
    {
        std::scoped_lock lock(_mutex);
        existingPopup = _popup.get();
    }

    while (existingPopup && IsWindow(existingPopup))
    {
        Debug::Perf::EmitCounter(L"FileOps.InfoTask.EnsurePopupVisibleExistingCount");
        if (! forceExistingPopupVisible && IsIconic(existingPopup) != FALSE)
        {
            // A routine reveal updates the retained card state but respects an explicit minimize.
            return;
        }
        const bool capturePerf       = Debug::Perf::IsCaptureEnabled();
        const uint64_t showStartedUs = capturePerf ? PerfNowUs() : 0u;
        if (IsIconic(existingPopup) || IsWindowVisible(existingPopup) == FALSE)
        {
            ShowWindow(existingPopup, SW_SHOWNOACTIVATE);
        }
        const uint64_t showUs = capturePerf ? PerfElapsedUs(showStartedUs) : 0u;

        if (! IsWindow(existingPopup))
        {
            if (capturePerf)
            {
                Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.ShowWindowUs", L"", showUs, 0u, 0u, E_HANDLE);
            }

            std::scoped_lock lock(_mutex);
            existingPopup = _popup.get();
            continue;
        }

        RECT popupRect{};
        bool reposition = false;
        int targetX     = 0;
        int targetY     = 0;
        if (GetWindowRect(existingPopup, &popupRect) != 0)
        {
            HMONITOR monitor = nullptr;
            if (ownerWindow)
            {
                monitor = MonitorFromWindow(ownerWindow, MONITOR_DEFAULTTONEAREST);
            }
            if (! monitor)
            {
                monitor = MonitorFromWindow(existingPopup, MONITOR_DEFAULTTONEAREST);
            }

            MONITORINFO mi{};
            mi.cbSize = sizeof(mi);
            if (monitor && GetMonitorInfoW(monitor, &mi) != 0)
            {
                const RECT& work  = mi.rcWork;
                const LONG width  = popupRect.right - popupRect.left;
                const LONG height = popupRect.bottom - popupRect.top;

                if (work.right > work.left && width > 0 && work.bottom > work.top && height > 0)
                {
                    const LONG maxX = std::max(work.left, work.right - width);
                    const LONG maxY = std::max(work.top, work.bottom - height);

                    const LONG clampedX = std::clamp(popupRect.left, work.left, maxX);
                    const LONG clampedY = std::clamp(popupRect.top, work.top, maxY);

                    targetX = static_cast<int>(clampedX);
                    targetY = static_cast<int>(clampedY);

                    reposition = clampedX != popupRect.left || clampedY != popupRect.top;
                }
            }
        }

        const UINT flags = SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW | (reposition ? 0u : SWP_NOMOVE) | (forceExistingPopupVisible ? 0u : SWP_NOZORDER);

        if (! IsWindow(existingPopup))
        {
            std::scoped_lock lock(_mutex);
            existingPopup = _popup.get();
            continue;
        }

        // Attention and explicit requests may raise an existing popup without activating it.
        // Routine updates preserve z-order; a restored/newly shown window stays non-activating.
        const uint64_t positionStartedUs = capturePerf ? PerfNowUs() : 0u;
        SetWindowPos(existingPopup, forceExistingPopupVisible ? HWND_TOP : nullptr, targetX, targetY, 0, 0, flags);
        const uint64_t positionUs = capturePerf ? PerfElapsedUs(positionStartedUs) : 0u;

        if (! IsWindow(existingPopup))
        {
            if (capturePerf)
            {
                Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.SetWindowPosUs", L"", positionUs, 0u, 0u, E_HANDLE);
            }

            std::scoped_lock lock(_mutex);
            existingPopup = _popup.get();
            continue;
        }

        const uint64_t invalidateStartedUs = capturePerf ? PerfNowUs() : 0u;
        InvalidateRect(existingPopup, nullptr, FALSE);
        const uint64_t invalidateUs = capturePerf ? PerfElapsedUs(invalidateStartedUs) : 0u;
        if (capturePerf)
        {
            Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.ShowWindowUs", L"", showUs, 0u, 1u, S_OK);
            Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.SetWindowPosUs", L"", positionUs, 0u, 1u, S_OK);
            Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.InvalidateUs", L"", invalidateUs, 0u, 1u, S_OK);
        }
        Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisibleUs", L"", PerfElapsedUs(startedUs), 0u, 1u, S_OK);
        return;
    }

    std::weak_ptr<void> uiLifetime;
    {
        std::scoped_lock lock(_mutex);
        uiLifetime = _uiLifetime;
    }

    HWND popup              = FileOperationsPopup::Create(this, &_owner, ownerWindow, std::move(uiLifetime));
    const uint64_t createUs = PerfElapsedUs(startedUs);
    if (! popup)
    {
        if (Debug::Perf::IsCaptureEnabled())
        {
            Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.CreateUs", L"", createUs, 0u, 0u, E_FAIL);
        }
        Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisibleUs", L"", PerfElapsedUs(startedUs), 0u, 0u, E_FAIL);
        return;
    }

    {
        std::scoped_lock lock(_mutex);
        _popup.reset(popup);
    }

    Debug::Perf::EmitCounter(L"FileOps.InfoTask.EnsurePopupVisibleCreateCount");
    // Metadata can finish while a routine reveal is creating the window. Take
    // its queued refresh before preparing the frame so this reveal carries it.
    const bool prepareFrame = reason == PopupRevealReason::ExplicitShow || reason == PopupRevealReason::ActionableTask ||
                              (reason == PopupRevealReason::RoutineTask && _actionablePromptPresentationPending.exchange(false, std::memory_order_acq_rel));
    // Reveal a prepared frame with the positioning call below so the first
    // show already has its client surface.
    const bool preparedFrame = prepareFrame && FileOperationsPopup::PrepareFrameForShow(popup);
    if (! IsWindow(popup))
        return;
    const bool capturePerf       = Debug::Perf::IsCaptureEnabled();
    const uint64_t showStartedUs = capturePerf ? PerfNowUs() : 0u;
    if (! preparedFrame)
        ShowWindow(popup, SW_SHOWNOACTIVATE);
    const uint64_t showUs = capturePerf ? PerfElapsedUs(showStartedUs) : 0u;
    if (! IsWindow(popup))
    {
        if (capturePerf)
        {
            Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.ShowWindowUs", L"", showUs, 1u, 0u, E_HANDLE);
        }
        Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisibleUs", L"", PerfElapsedUs(startedUs), 1u, 0u, E_HANDLE);
        return;
    }
    RECT popupRect{};
    bool reposition = false;
    int targetX     = 0;
    int targetY     = 0;
    if (GetWindowRect(popup, &popupRect) != 0)
    {
        HMONITOR monitor = nullptr;
        if (ownerWindow)
        {
            monitor = MonitorFromWindow(ownerWindow, MONITOR_DEFAULTTONEAREST);
        }
        if (! monitor)
        {
            monitor = MonitorFromWindow(popup, MONITOR_DEFAULTTONEAREST);
        }

        MONITORINFO mi{};
        mi.cbSize = sizeof(mi);
        if (monitor && GetMonitorInfoW(monitor, &mi) != 0)
        {
            const RECT& work  = mi.rcWork;
            const LONG width  = popupRect.right - popupRect.left;
            const LONG height = popupRect.bottom - popupRect.top;

            if (work.right > work.left && width > 0 && work.bottom > work.top && height > 0)
            {
                const LONG maxX = std::max(work.left, work.right - width);
                const LONG maxY = std::max(work.top, work.bottom - height);

                const LONG clampedX = std::clamp(popupRect.left, work.left, maxX);
                const LONG clampedY = std::clamp(popupRect.top, work.top, maxY);

                targetX = static_cast<int>(clampedX);
                targetY = static_cast<int>(clampedY);

                reposition = clampedX != popupRect.left || clampedY != popupRect.top;
            }
        }
    }

    const UINT flags                 = SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW | (reposition ? 0u : SWP_NOMOVE);
    const uint64_t positionStartedUs = capturePerf ? PerfNowUs() : 0u;
    SetWindowPos(popup, HWND_TOP, targetX, targetY, 0, 0, flags);
    const uint64_t positionUs = capturePerf ? PerfElapsedUs(positionStartedUs) : 0u;
    if (! IsWindow(popup))
    {
        if (capturePerf)
        {
            Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.SetWindowPosUs", L"", positionUs, 1u, 0u, E_HANDLE);
        }
        Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisibleUs", L"", PerfElapsedUs(startedUs), 1u, 0u, E_HANDLE);
        return;
    }
    const uint64_t invalidateStartedUs = capturePerf ? PerfNowUs() : 0u;
    // The host can validate the first paint against its prepared frame. A
    // fallback or a move to a new monitor may still need a paint at show time.
    if (! preparedFrame || reposition)
        InvalidateRect(popup, nullptr, FALSE);
    if (reason == PopupRevealReason::ExplicitShow)
        FileOperationsPopup::RefreshTelemetry(popup, true);
    const uint64_t invalidateUs = capturePerf ? PerfElapsedUs(invalidateStartedUs) : 0u;
    if (capturePerf)
    {
        Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.CreateUs", L"", createUs, 1u, 1u, S_OK);
        Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.ShowWindowUs", L"", showUs, 1u, 1u, S_OK);
        Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.SetWindowPosUs", L"", positionUs, 1u, 1u, S_OK);
        Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisible.InvalidateUs", L"", invalidateUs, 1u, 1u, S_OK);
    }
    Debug::Perf::Emit(L"FileOps.InfoTask.EnsurePopupVisibleUs", L"", PerfElapsedUs(startedUs), 1u, 1u, S_OK);
}

void FolderWindow::FileOperationState::ShowPopup() noexcept
{
    // This entry is the explicit View command. Automatic task presentation still
    // uses EnsurePopupVisible without activation. Preserve an intervening change
    // of foreground window or focus, but do not treat the command's own key-up as
    // intervening input: cold creation can update GetLastInputInfo after dispatch.
    const std::weak_ptr<void> lifetime = _uiLifetime;
    const HWND ownerWindow             = GetAncestor(_owner.GetHwnd(), GA_ROOT);
    const HWND foreground              = GetForegroundWindow();
    const HWND focus                   = GetFocus();
    _actionablePromptPresentationPending.store(false, std::memory_order_release);
    RevealPendingTasksImmediately();
    EnsurePopupVisible(PopupRevealReason::ExplicitShow);
    if (lifetime.expired())
        return;
    const HWND popup = _popup.get();
    if (! popup || (foreground != ownerWindow && foreground != popup) || GetForegroundWindow() != foreground || GetFocus() != focus)
        return;
    if (Common::RequestForegroundWindow(popup) && ! lifetime.expired() && _popup.get() == popup && GetForegroundWindow() == popup)
        SetFocus(popup);
}

void FolderWindow::FileOperationState::OnPopupHiddenByUser() noexcept
{
    // A Close that follows publication wins over an already queued presentation wake.
    // A later actionable publication stores true again and restores the decision surface.
    _actionablePromptPresentationPending.store(false, std::memory_order_release);
}
