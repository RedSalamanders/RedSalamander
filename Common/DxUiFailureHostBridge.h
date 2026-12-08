#pragma once

#include <cstdint>

#ifndef WIN32_LEAN_AND_MEAN
#define WIN32_LEAN_AND_MEAN
#endif
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

#ifndef COMMON_API
#ifdef COMMON_EXPORTS
#define COMMON_API __declspec(dllexport)
#else
#define COMMON_API __declspec(dllimport)
#endif
#endif

namespace Common::DxUiFailureBridge
{
using DeferredModuleDetachFn = HRESULT (*)(void* context) noexcept;

// Publishes the process-owned DxUi::Failure::HostServices table so independently linked
// plugin modules can attach without installing competing process-wide hooks.
[[nodiscard]] COMMON_API HRESULT PublishProcessDxUiFailureServices(const void* hostServices, uint32_t sizeBytes, uint32_t protocolVersion) noexcept;

// Unpublishes the exact published HostServices pointer during process shutdown.
[[nodiscard]] COMMON_API HRESULT UnpublishProcessDxUiFailureServices(const void* hostServices) noexcept;

// Returns the published HostServices pointer only when sizeBytes and protocolVersion match
// exactly; returns nullptr when no compatible process host is active.
[[nodiscard]] COMMON_API const void* GetProcessDxUiFailureServices(uint32_t expectedSizeBytes, uint32_t expectedProtocolVersion) noexcept;

// Registers a plugin module's deferred detach callback when RedSalamanderPluginShutdown
// encounters ERROR_BUSY due to still-live UIA/async peers.
[[nodiscard]] COMMON_API HRESULT RegisterDeferredDxUiModuleDetach(void* token, DeferredModuleDetachFn callback, void* context) noexcept;

// Removes a previously registered deferred detach callback (for example, once detached
// synchronously or before module unload).
COMMON_API void UnregisterDeferredDxUiModuleDetach(void* token) noexcept;

// Invokes every registered deferred module detach callback outside the bridge lock.
// Returns S_OK when no deferred detach entries remain, or HRESULT_FROM_WIN32(ERROR_BUSY) /
// the first non-busy failure HRESULT when any entry stays attached.
[[nodiscard]] COMMON_API HRESULT TryDetachDeferredDxUiModules() noexcept;
} // namespace Common::DxUiFailureBridge
