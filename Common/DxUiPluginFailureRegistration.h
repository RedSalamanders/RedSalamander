#pragma once

#include <atomic>

#include "DxUiFailureHostBridge.h"
#include <DxUi/DxUi.h>
#include <DxUi/Failure.h>

#ifndef WIN32_LEAN_AND_MEAN
#define WIN32_LEAN_AND_MEAN
#endif
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

namespace Common::DxUiPluginFailure
{
using CanUnloadModuleFn = bool (*)() noexcept;

namespace Detail
{
inline SRWLOCK g_registrationLock = SRWLOCK_INIT;
inline DxUi::Failure::ModuleRegistration g_moduleRegistration;
inline char g_deferredTokenAnchor = 0;

struct DeferredDetachRegistrationGuard final
{
    DeferredDetachRegistrationGuard() noexcept = default;
    ~DeferredDetachRegistrationGuard() noexcept
    {
        DxUiFailureBridge::UnregisterDeferredDxUiModuleDetach(&g_deferredTokenAnchor);
    }

    DeferredDetachRegistrationGuard(const DeferredDetachRegistrationGuard&)            = delete;
    DeferredDetachRegistrationGuard& operator=(const DeferredDetachRegistrationGuard&) = delete;
    DeferredDetachRegistrationGuard(DeferredDetachRegistrationGuard&&)                 = delete;
    DeferredDetachRegistrationGuard& operator=(DeferredDetachRegistrationGuard&&)      = delete;
};

// Declared after g_moduleRegistration so DLL unload unregisters the deferred detach callback
// before ~ModuleRegistration runs.
inline DeferredDetachRegistrationGuard g_deferredDetachRegistrationGuard;
inline std::atomic<bool> g_shutdownRequested{false};
inline std::atomic<CanUnloadModuleFn> g_canUnloadPredicate{nullptr};

class ExclusiveLock final
{
public:
    explicit ExclusiveLock(SRWLOCK& lock) noexcept : _lock(&lock)
    {
        AcquireSRWLockExclusive(_lock);
    }
    ~ExclusiveLock()
    {
        ReleaseSRWLockExclusive(_lock);
    }
    ExclusiveLock(const ExclusiveLock&)            = delete;
    ExclusiveLock& operator=(const ExclusiveLock&) = delete;
    ExclusiveLock(ExclusiveLock&&)                 = delete;
    ExclusiveLock& operator=(ExclusiveLock&&)      = delete;

private:
    SRWLOCK* _lock = nullptr;
};

[[nodiscard]] inline HRESULT TryDetachInternal() noexcept
{
    if (! DxUi::Failure::IsConfigured())
    {
        return S_FALSE;
    }

    const CanUnloadModuleFn predicate = g_canUnloadPredicate.load(std::memory_order_acquire);
    if (predicate != nullptr && ! predicate())
    {
        return HRESULT_FROM_WIN32(ERROR_BUSY);
    }

    DxUi::ShutdownAllWindowHostsForProcessExit();
    DxUi::ShutdownNativeTextInputForCurrentThread();
    const ExclusiveLock guard(g_registrationLock);
    const CanUnloadModuleFn guardedPredicate = g_canUnloadPredicate.load(std::memory_order_acquire);
    if (guardedPredicate != nullptr && ! guardedPredicate())
    {
        return HRESULT_FROM_WIN32(ERROR_BUSY);
    }
    return g_moduleRegistration.Detach();
}

[[nodiscard]] inline HRESULT DeferredDetachThunk(void*) noexcept
{
    return TryDetachInternal();
}
} // namespace Detail

// Ensures this DLL's static DxUi::Failure module gate is registered with the process
// owner's HostServices before any DxUi objects are constructed. Fail-closed if no
// compatible process host is published; plugins never install ProcessHooks themselves.
[[nodiscard]] inline HRESULT EnsureRegistered() noexcept
{
    Detail::g_shutdownRequested.store(false, std::memory_order_release);
    if (DxUi::Failure::IsConfigured())
    {
        DxUiFailureBridge::UnregisterDeferredDxUiModuleDetach(&Detail::g_deferredTokenAnchor);
        return S_OK;
    }

    const void* rawServices = DxUiFailureBridge::GetProcessDxUiFailureServices(sizeof(DxUi::Failure::HostServices), DxUi::Failure::ProtocolVersion);
    if (! rawServices)
    {
        return CO_E_NOTINITIALIZED;
    }

    const auto* services = static_cast<const DxUi::Failure::HostServices*>(rawServices);
    if (services->size != sizeof(DxUi::Failure::HostServices) || services->version != DxUi::Failure::ProtocolVersion)
    {
        return E_INVALIDARG;
    }

    const Detail::ExclusiveLock guard(Detail::g_registrationLock);
    Detail::g_shutdownRequested.store(false, std::memory_order_release);
    DxUiFailureBridge::UnregisterDeferredDxUiModuleDetach(&Detail::g_deferredTokenAnchor);
    const HRESULT hr = Detail::g_moduleRegistration.Attach(*services);
    if (hr == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) && DxUi::Failure::IsConfigured())
    {
        return S_OK;
    }
    return hr;
}

// Attempts to quiet DxUi hosts/TSF in this module and detach ModuleRegistration.
// When canUnloadModule returns false or ERROR_BUSY is returned because retained COM/UIA/async
// objects still pin the host, registers a deferred detach callback in Common.dll so polling
// CanUnloadNow() or ProcessHooks::Retire can detach cleanly once the module goes quiescent.
[[nodiscard]] inline HRESULT TryDetach(CanUnloadModuleFn canUnloadModule = nullptr) noexcept
{
    Detail::g_canUnloadPredicate.store(canUnloadModule, std::memory_order_release);
    Detail::g_shutdownRequested.store(true, std::memory_order_release);

    if (canUnloadModule != nullptr && ! canUnloadModule())
    {
        static_cast<void>(DxUiFailureBridge::RegisterDeferredDxUiModuleDetach(&Detail::g_deferredTokenAnchor, &Detail::DeferredDetachThunk, nullptr));
        return HRESULT_FROM_WIN32(ERROR_BUSY);
    }

    const HRESULT hr = Detail::TryDetachInternal();
    if (SUCCEEDED(hr))
    {
        DxUiFailureBridge::UnregisterDeferredDxUiModuleDetach(&Detail::g_deferredTokenAnchor);
        return hr;
    }

    if (hr == HRESULT_FROM_WIN32(ERROR_BUSY))
    {
        static_cast<void>(DxUiFailureBridge::RegisterDeferredDxUiModuleDetach(&Detail::g_deferredTokenAnchor, &Detail::DeferredDetachThunk, nullptr));
    }
    return hr;
}

[[nodiscard]] inline bool CanUnloadNow(bool moduleCanUnload = true) noexcept
{
    if (! moduleCanUnload)
    {
        return false;
    }

    if (Detail::g_shutdownRequested.load(std::memory_order_acquire) && DxUi::Failure::IsConfigured())
    {
        static_cast<void>(TryDetach(Detail::g_canUnloadPredicate.load(std::memory_order_acquire)));
    }
    return ! DxUi::Failure::IsConfigured();
}
} // namespace Common::DxUiPluginFailure
