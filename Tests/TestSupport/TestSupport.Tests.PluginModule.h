#pragma once

#include <cstring>
#include <utility>

#ifndef WIN32_LEAN_AND_MEAN
#define WIN32_LEAN_AND_MEAN
#endif
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <Windows.h>

#include <objbase.h>

#include <UIAutomation.h>

#pragma warning(push)
#pragma warning(disable : 4625 4626 5026 5027 4514 4820 28182)
#include <wil/resource.h>
#pragma warning(pop)

#pragma comment(lib, "uiautomationcore.lib")

namespace RedSalamander::TestSupport
{
class ScopedPluginModule final
{
public:
    ScopedPluginModule() noexcept = default;

    explicit ScopedPluginModule(HMODULE handle) noexcept : _module(handle)
    {
    }

    ~ScopedPluginModule()
    {
        reset();
    }

    ScopedPluginModule(const ScopedPluginModule&)            = delete;
    ScopedPluginModule& operator=(const ScopedPluginModule&) = delete;
    ScopedPluginModule(ScopedPluginModule&&) noexcept        = default;

    ScopedPluginModule& operator=(ScopedPluginModule&& other) noexcept
    {
        if (this != &other)
        {
            reset();
            _module = std::move(other._module);
        }
        return *this;
    }

    void reset(HMODULE handle = nullptr) noexcept
    {
        if (_module)
        {
            const FARPROC shutdownProc  = ::GetProcAddress(_module.get(), "RedSalamanderPluginShutdown");
            const FARPROC canUnloadProc = ::GetProcAddress(_module.get(), "RedSalamanderPluginCanUnloadNow");

            using ShutdownFn      = void(__stdcall*)();
            using CanUnloadFn     = BOOL(__stdcall*)();
            ShutdownFn shutdown   = nullptr;
            CanUnloadFn canUnload = nullptr;

            if (shutdownProc)
            {
                std::memcpy(&shutdown, &shutdownProc, sizeof(shutdown));
                shutdown();
            }
            if (canUnloadProc)
            {
                std::memcpy(&canUnload, &canUnloadProc, sizeof(canUnload));
            }

            if (canUnload && canUnload() == FALSE)
            {
                static_cast<void>(::UiaDisconnectAllProviders());
                for (int attempt = 0; attempt < 20; ++attempt)
                {
                    MSG message{};
                    while (::PeekMessageW(&message, nullptr, 0u, 0u, PM_REMOVE))
                    {
                        static_cast<void>(::TranslateMessage(&message));
                        static_cast<void>(::DispatchMessageW(&message));
                    }
                    if (shutdown)
                    {
                        shutdown();
                    }
                    if (canUnload() != FALSE)
                    {
                        break;
                    }
                    ::Sleep(15u);
                }
            }

            if (canUnload && canUnload() == FALSE)
            {
                // Avoid FreeLibrary while UIA or an async worker still pins a DxUi module.
                static_cast<void>(_module.release());
            }
            else
            {
                _module.reset();
            }
        }

        _module.reset(handle);
    }

    [[nodiscard]] HMODULE release() noexcept
    {
        return _module.release();
    }

    [[nodiscard]] HMODULE get() const noexcept
    {
        return _module.get();
    }

    [[nodiscard]] bool is_valid() const noexcept
    {
        return _module.is_valid();
    }

    [[nodiscard]] explicit operator bool() const noexcept
    {
        return static_cast<bool>(_module);
    }

private:
    wil::unique_hmodule _module;
};
} // namespace RedSalamander::TestSupport
