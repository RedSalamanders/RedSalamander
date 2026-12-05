#include "DxUiFailureHostBridge.h"

#include <array>
#include <cstddef>

namespace Common::DxUiFailureBridge
{
namespace
{
struct PublishedHostState final
{
    const void* services     = nullptr;
    uint32_t sizeBytes       = 0u;
    uint32_t protocolVersion = 0u;
};

struct DeferredDetachEntry final
{
    void* token                     = nullptr;
    DeferredModuleDetachFn callback = nullptr;
    void* context                   = nullptr;
};

SRWLOCK g_bridgeLock = SRWLOCK_INIT;
PublishedHostState g_published{};
std::array<DeferredDetachEntry, 64> g_deferredDetaches{};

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

class SharedLock final
{
public:
    explicit SharedLock(SRWLOCK& lock) noexcept : _lock(&lock)
    {
        AcquireSRWLockShared(_lock);
    }
    ~SharedLock()
    {
        ReleaseSRWLockShared(_lock);
    }
    SharedLock(const SharedLock&)            = delete;
    SharedLock& operator=(const SharedLock&) = delete;
    SharedLock(SharedLock&&)                 = delete;
    SharedLock& operator=(SharedLock&&)      = delete;

private:
    SRWLOCK* _lock = nullptr;
};
} // namespace

HRESULT PublishProcessDxUiFailureServices(const void* hostServices, uint32_t sizeBytes, uint32_t protocolVersion) noexcept
{
    if (! hostServices || sizeBytes == 0u || protocolVersion == 0u)
    {
        return E_INVALIDARG;
    }

    const ExclusiveLock guard(g_bridgeLock);
    if (g_published.services != nullptr)
    {
        return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
    }

    g_published.services        = hostServices;
    g_published.sizeBytes       = sizeBytes;
    g_published.protocolVersion = protocolVersion;
    return S_OK;
}

HRESULT UnpublishProcessDxUiFailureServices(const void* hostServices) noexcept
{
    if (! hostServices)
    {
        return E_INVALIDARG;
    }

    const ExclusiveLock guard(g_bridgeLock);
    if (g_published.services == nullptr)
    {
        return S_FALSE;
    }
    if (g_published.services != hostServices)
    {
        return E_INVALIDARG;
    }

    g_published = {};
    return S_OK;
}

const void* GetProcessDxUiFailureServices(uint32_t expectedSizeBytes, uint32_t expectedProtocolVersion) noexcept
{
    if (expectedSizeBytes == 0u || expectedProtocolVersion == 0u)
    {
        return nullptr;
    }

    const SharedLock guard(g_bridgeLock);
    if (! g_published.services || g_published.sizeBytes != expectedSizeBytes || g_published.protocolVersion != expectedProtocolVersion)
    {
        return nullptr;
    }
    return g_published.services;
}

HRESULT RegisterDeferredDxUiModuleDetach(void* token, DeferredModuleDetachFn callback, void* context) noexcept
{
    if (! token || ! callback)
    {
        return E_INVALIDARG;
    }

    const ExclusiveLock guard(g_bridgeLock);
    std::size_t freeSlot = g_deferredDetaches.size();
    for (std::size_t index = 0u; index < g_deferredDetaches.size(); ++index)
    {
        if (g_deferredDetaches[index].token == token)
        {
            g_deferredDetaches[index].callback = callback;
            g_deferredDetaches[index].context  = context;
            return S_FALSE;
        }
        if (g_deferredDetaches[index].token == nullptr && freeSlot == g_deferredDetaches.size())
        {
            freeSlot = index;
        }
    }

    if (freeSlot == g_deferredDetaches.size())
    {
        return E_BOUNDS;
    }

    g_deferredDetaches[freeSlot] = DeferredDetachEntry{
        .token    = token,
        .callback = callback,
        .context  = context,
    };
    return S_OK;
}

void UnregisterDeferredDxUiModuleDetach(void* token) noexcept
{
    if (! token)
    {
        return;
    }

    const ExclusiveLock guard(g_bridgeLock);
    for (DeferredDetachEntry& entry : g_deferredDetaches)
    {
        if (entry.token == token)
        {
            entry = {};
        }
    }
}

HRESULT TryDetachDeferredDxUiModules() noexcept
{
    std::array<DeferredDetachEntry, 64> snapshot{};
    std::size_t count = 0u;
    {
        const SharedLock guard(g_bridgeLock);
        for (const DeferredDetachEntry& entry : g_deferredDetaches)
        {
            if (entry.token != nullptr && entry.callback != nullptr)
            {
                snapshot[count++] = entry;
            }
        }
    }

    if (count == 0u)
    {
        return S_OK;
    }

    HRESULT aggregateResult = S_OK;
    for (std::size_t index = 0u; index < count; ++index)
    {
        const DeferredDetachEntry& entry = snapshot[index];
        const HRESULT hr                 = entry.callback(entry.context);
        if (SUCCEEDED(hr))
        {
            const ExclusiveLock guard(g_bridgeLock);
            for (DeferredDetachEntry& slot : g_deferredDetaches)
            {
                if (slot.token == entry.token && slot.callback == entry.callback)
                {
                    slot = {};
                }
            }
        }
        else if (aggregateResult == S_OK || aggregateResult == HRESULT_FROM_WIN32(ERROR_BUSY))
        {
            aggregateResult = hr;
        }
    }

    return aggregateResult;
}
} // namespace Common::DxUiFailureBridge
