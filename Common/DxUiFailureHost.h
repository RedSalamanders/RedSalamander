#pragma once

#include "DxUiFailureHostBridge.h"
#include <DxUi/Failure.h>

#ifndef WIN32_LEAN_AND_MEAN
#define WIN32_LEAN_AND_MEAN
#endif
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <Windows.h>

#include <objbase.h>

#include <UIAutomation.h>
#include <atomic>
#include <cstdint>
#include <iterator>

#pragma warning(push)
#pragma warning(disable : 4625 4626 5026 5027 4514 4820 28182)
#include <wil/resource.h>
#pragma warning(pop)

#pragma comment(lib, "uiautomationcore.lib")

namespace Common
{
// Process-owned DxUi failure host. Start after COM STA initialization and before constructing
// DxUi controls or loading DxUi-linking plugins. Retire on the same owner thread outside any
// Failure::Scope or window procedure after views, workers, and plugin modules quiesce.
#pragma warning(push)
// Owner: Common / DxUi failure host. Embedded DxUi::Failure::Record (CONTEXT) intentionally adds harmless ARM64 aggregate padding.
#pragma warning(disable : 4324)
class DxUiFailureHost final
{
public:
    using ReportCallbackFn = HRESULT (*)(const DxUi::Failure::Record& record) noexcept;

    DxUiFailureHost() noexcept = default;
    ~DxUiFailureHost()
    {
        const HRESULT retired = Retire(5000u);
        if (FAILED(retired))
        {
            DxUi::Failure::FailContract(retired);
        }
        StopWriterThread();
    }

    DxUiFailureHost(const DxUiFailureHost&)            = delete;
    DxUiFailureHost& operator=(const DxUiFailureHost&) = delete;
    DxUiFailureHost(DxUiFailureHost&&)                 = delete;
    DxUiFailureHost& operator=(DxUiFailureHost&&)      = delete;

    [[nodiscard]] HRESULT Start(ReportCallbackFn reportCallback = nullptr) noexcept
    {
        static_assert(DxUi::Failure::ProtocolVersion == 2u);
        if (_writer || _hooks.Services() != nullptr)
        {
            return E_UNEXPECTED;
        }

        auto cleanup = wil::scope_exit([this]() noexcept
        {
            if (const auto* services = _hooks.Services())
            {
                static_cast<void>(DxUiFailureBridge::UnpublishProcessDxUiFailureServices(services));
                static_cast<void>(_hooks.Uninstall());
            }
            StopWriterThread();
            _reportCallback = nullptr;
            _ownerThread    = 0u;
        });

        _request.reset(CreateEventW(nullptr, FALSE, FALSE, nullptr));
        if (! _request)
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }

        _stop.reset(CreateEventW(nullptr, TRUE, FALSE, nullptr));
        if (! _stop)
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }

        _done.reset(CreateEventW(nullptr, TRUE, FALSE, nullptr));
        if (! _done)
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }

        _reportCallback = reportCallback;
        _reportState.store(0u, std::memory_order_release);
        _result.store(E_PENDING, std::memory_order_release);

        _writer.reset(CreateThread(nullptr, 0u, Writer, this, 0u, nullptr));
        if (! _writer)
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }

        const HRESULT installed = _hooks.Install(Report, this);
        if (FAILED(installed))
        {
            return installed;
        }

        const auto* services = _hooks.Services();
        if (! services)
        {
            return E_UNEXPECTED;
        }

        const HRESULT published = DxUiFailureBridge::PublishProcessDxUiFailureServices(services, services->size, services->version);
        if (FAILED(published))
        {
            return published;
        }

        _ownerThread = GetCurrentThreadId();
        cleanup.release();
        return S_OK;
    }

    // Application shutdown only, outside any window procedure or Failure::Scope, after closing
    // views/plugins. Retries ERROR_BUSY while disconnecting UIA peers and pumping owner messages.
    [[nodiscard]] HRESULT Retire(DWORD timeoutMs = 5000u) noexcept
    {
        if (timeoutMs == INFINITE)
        {
            return E_INVALIDARG;
        }
        const auto* services = _hooks.Services();
        if (! services)
        {
            return S_FALSE;
        }
        if (_ownerThread != GetCurrentThreadId())
        {
            return RPC_E_WRONG_THREAD;
        }

        const ULONGLONG started = GetTickCount64();
        bool sawQuit            = false;
        WPARAM quitCode         = 0;
        const auto restoreQuit  = wil::scope_exit([&]() noexcept
        {
            if (sawQuit)
            {
                PostQuitMessage(static_cast<int>(quitCode));
            }
        });

        for (;;)
        {
            static_cast<void>(DxUiFailureBridge::TryDetachDeferredDxUiModules());
            const HRESULT retired = _hooks.Uninstall();
            if (retired != HRESULT_FROM_WIN32(ERROR_BUSY))
            {
                static_cast<void>(DxUiFailureBridge::UnpublishProcessDxUiFailureServices(services));
                StopWriterThread();
                _reportCallback = nullptr;
                _ownerThread    = 0u;
                return retired;
            }

            const ULONGLONG elapsed = GetTickCount64() - started;
            if (elapsed >= timeoutMs)
            {
                return HRESULT_FROM_WIN32(ERROR_TIMEOUT);
            }

            const HRESULT disconnected = DxUi::Failure::InvokeNative(&UiaDisconnectAllProviders);
            if (FAILED(disconnected))
            {
                return disconnected;
            }

            const ULONGLONG afterCleanup = GetTickCount64() - started;
            if (afterCleanup >= timeoutMs)
            {
                return HRESULT_FROM_WIN32(ERROR_TIMEOUT);
            }

            const ULONGLONG remaining = timeoutMs - afterCleanup;
            const DWORD wait          = static_cast<DWORD>(remaining < 50u ? remaining : 50u);
            const DWORD waited        = MsgWaitForMultipleObjectsEx(0u, nullptr, wait, QS_ALLINPUT, MWMO_INPUTAVAILABLE);
            if (waited == WAIT_FAILED)
            {
                return HRESULT_FROM_WIN32(GetLastError());
            }
            if (waited != WAIT_OBJECT_0)
            {
                continue;
            }

            for (unsigned count = 0u; count < 64u; ++count)
            {
                MSG message{};
                if (! PeekMessageW(&message, nullptr, 0u, 0u, PM_REMOVE))
                {
                    break;
                }
                if (message.message == WM_QUIT)
                {
                    if (! sawQuit)
                    {
                        quitCode = message.wParam;
                    }
                    sawQuit = true;
                    continue;
                }
                static_cast<void>(TranslateMessage(&message));
                static_cast<void>(DispatchMessageW(&message));
            }
        }
    }

    [[nodiscard]] bool IsActive() const noexcept
    {
        return _hooks.Services() != nullptr;
    }

    [[nodiscard]] const DxUi::Failure::HostServices* Services() const noexcept
    {
        return _hooks.Services();
    }

private:
    void StopWriterThread() noexcept
    {
        if (_stop)
        {
            static_cast<void>(SetEvent(_stop.get()));
        }
        if (_writer)
        {
            static_cast<void>(WaitForSingleObject(_writer.get(), INFINITE));
        }
        _writer.reset();
        _done.reset();
        _stop.reset();
        _request.reset();
    }

    static HRESULT Report(void* context, const DxUi::Failure::Record& record) noexcept
    {
        auto& owner       = *static_cast<DxUiFailureHost*>(context);
        unsigned expected = 0u;
        if (! owner._reportState.compare_exchange_strong(expected, 1u, std::memory_order_acq_rel))
        {
            return HRESULT_FROM_WIN32(ERROR_BUSY);
        }
        owner._record = record;
        owner._reportState.store(2u, std::memory_order_release);
        if (! SetEvent(owner._request.get()))
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }
        const DWORD waited = WaitForSingleObject(owner._done.get(), 15000u);
        if (waited != WAIT_OBJECT_0)
        {
            return HRESULT_FROM_WIN32(waited == WAIT_TIMEOUT ? ERROR_TIMEOUT : GetLastError());
        }
        return owner._result.load(std::memory_order_acquire);
    }

    static DWORD WINAPI Writer(void* context) noexcept
    {
        auto& owner = *static_cast<DxUiFailureHost*>(context);
        const HANDLE events[]{owner._stop.get(), owner._request.get()};
        for (;;)
        {
            const DWORD waited = WaitForMultipleObjects(static_cast<DWORD>(std::size(events)), events, FALSE, INFINITE);
            if (waited == WAIT_OBJECT_0)
            {
                return 0u;
            }
            if (waited != WAIT_OBJECT_0 + 1u)
            {
                return GetLastError();
            }
            if (owner._reportState.load(std::memory_order_acquire) != 2u)
            {
                continue;
            }
            const HRESULT result = owner._reportCallback ? owner._reportCallback(owner._record) : S_OK;
            owner._result.store(result, std::memory_order_release);
            static_cast<void>(SetEvent(owner._done.get()));
        }
    }

    DxUi::Failure::Record _record{};
    DxUi::Failure::ProcessHooks _hooks;
    wil::unique_handle _request;
    wil::unique_handle _stop;
    wil::unique_handle _done;
    wil::unique_handle _writer;
    ReportCallbackFn _reportCallback = nullptr;
    DWORD _ownerThread               = 0u;
    std::atomic<unsigned> _reportState{0u};
    std::atomic<HRESULT> _result{E_PENDING};
};
#pragma warning(pop)
} // namespace Common
