#pragma once

#include "LocalFileTransaction.h"

#include <atomic>
#include <exception>
#include <format>
#include <memory>
#include <new>
#include <shobjidl.h>
#include <string>
#include <string_view>

#pragma warning(push)
#pragma warning(disable : 4625 4626 5026 5027 28182)
#include <wil/com.h>
#include <wil/resource.h>
#pragma warning(pop)

namespace Common::Files
{
struct GuardedSaveSelection final
{
    std::filesystem::path path;
    std::optional<LocalFileVersion> acceptedVersion;
};

using GuardedSaveRefusalCallback = void (*)(HWND ownerWindow, const std::filesystem::path& path, HRESULT hr, void* context) noexcept;

struct GuardedSaveDialogOptions final
{
    const wchar_t* errorCaption          = nullptr;
    const wchar_t* errorMessagePrefix    = nullptr;
    GuardedSaveRefusalCallback onRefused = nullptr;
    void* refusalContext                 = nullptr;
};

#ifdef ENABLE_TESTS
namespace Testing
{
inline std::atomic<bool> g_failNextGuardedSaveDialogAllocation{false};

inline void FailNextGuardedSaveDialogAllocation() noexcept
{
    g_failNextGuardedSaveDialogAllocation.store(true, std::memory_order_release);
}
} // namespace Testing
#endif

namespace Detail
{
class SaveDestinationEvents final : public IFileDialogEvents
{
public:
    explicit SaveDestinationEvents(HWND owner = nullptr, const GuardedSaveDialogOptions* options = nullptr) noexcept
        : _owner(owner),
          _options(options != nullptr ? *options : GuardedSaveDialogOptions{})
    {
    }
    SaveDestinationEvents(const SaveDestinationEvents&)            = delete;
    SaveDestinationEvents& operator=(const SaveDestinationEvents&) = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID iid, void** result) noexcept override
    {
        if (! result)
        {
            return E_POINTER;
        }
        *result = nullptr;
        if (iid != __uuidof(IUnknown) && iid != __uuidof(IFileDialogEvents))
        {
            return E_NOINTERFACE;
        }
        *result = static_cast<IFileDialogEvents*>(this);
        AddRef();
        return S_OK;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _references.fetch_add(1u, std::memory_order_relaxed) + 1u;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG remaining = _references.fetch_sub(1u, std::memory_order_acq_rel) - 1u;
        if (remaining == 0u)
        {
            const std::unique_ptr<SaveDestinationEvents> finalOwner(this);
        }
        return remaining;
    }

    HRESULT STDMETHODCALLTYPE OnFileOk(IFileDialog*) noexcept override
    {
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE OnFolderChanging(IFileDialog*, IShellItem*) noexcept override
    {
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE OnFolderChange(IFileDialog*) noexcept override
    {
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE OnSelectionChange(IFileDialog*) noexcept override
    {
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE OnTypeChange(IFileDialog*) noexcept override
    {
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE OnShareViolation(IFileDialog* dialog, IShellItem* item, FDE_SHAREVIOLATION_RESPONSE* response) noexcept override
    {
        if (! response)
        {
            return E_POINTER;
        }
        _acceptedPath.clear();
        _acceptedVersion.reset();
        *response = FDESVR_REFUSE;

        std::filesystem::path targetPath;
        if (item)
        {
            wil::unique_cotaskmem_string path;
            if (SUCCEEDED(item->GetDisplayName(SIGDN_FILESYSPATH, path.put())) && path && path.get()[0] != L'\0')
            {
                try
                {
                    targetPath = path.get();
                }
                catch (const std::bad_alloc&)
                {
                    std::terminate();
                }
                catch (const std::exception&)
                {
                    targetPath.clear();
                }
            }
        }
        NotifyOverwriteRefusal(dialog, targetPath, HRESULT_FROM_WIN32(ERROR_SHARING_VIOLATION));
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE OnOverwrite(IFileDialog* dialog, IShellItem* item, FDE_OVERWRITE_RESPONSE* response) noexcept override
    {
        if (! item || ! response)
        {
            return E_POINTER;
        }
        _acceptedPath.clear();
        _acceptedVersion.reset();
        *response = FDEOR_REFUSE;
        wil::unique_cotaskmem_string path;
        const HRESULT nameHr = item->GetDisplayName(SIGDN_FILESYSPATH, path.put());
        if (FAILED(nameHr) || ! path || path.get()[0] == L'\0')
        {
            NotifyOverwriteRefusal(dialog, {}, FAILED(nameHr) ? nameHr : HRESULT_FROM_WIN32(ERROR_INVALID_NAME));
            return S_OK;
        }

        try
        {
            const std::filesystem::path targetPath(path.get());
            // Bind the version presented by the shell before its normal overwrite prompt.
            const HRESULT observeHr = ObserveLocalFileDestination(targetPath, _acceptedVersion);
            if (FAILED(observeHr))
            {
                _acceptedVersion.reset();
                NotifyOverwriteRefusal(dialog, targetPath, observeHr);
                return S_OK;
            }
            if (_acceptedVersion.has_value())
            {
                const std::wstring extended = Common::Paths::ToExtendedWin32Path(targetPath.native());
                wil::unique_hfile shareProbe(CreateFileW(
                    extended.c_str(), FILE_READ_ATTRIBUTES | DELETE, FILE_SHARE_READ, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr));
                if (! shareProbe)
                {
                    const DWORD err = GetLastError();
                    _acceptedVersion.reset();
                    NotifyOverwriteRefusal(dialog, targetPath, HRESULT_FROM_WIN32(err != ERROR_SUCCESS ? err : ERROR_SHARING_VIOLATION));
                    return S_OK;
                }
            }
            _acceptedPath = path.get();
            *response     = FDEOR_DEFAULT;
            return S_OK;
        }
        catch (const std::bad_alloc&)
        {
            std::terminate();
        }
        catch (const std::exception&)
        {
            _acceptedVersion.reset();
            NotifyOverwriteRefusal(dialog, {}, E_FAIL);
            return S_OK;
        }
    }

    [[nodiscard]] std::optional<LocalFileVersion> VersionFor(const std::filesystem::path& path) const noexcept
    {
        if (_acceptedPath.empty() || ! Common::Paths::NormalizedWindowsPathEqualsNoCase(path.native(), _acceptedPath))
        {
            return std::nullopt;
        }
        return _acceptedVersion;
    }

private:
    friend struct std::default_delete<SaveDestinationEvents>;
    ~SaveDestinationEvents() = default;

    void NotifyOverwriteRefusal(IFileDialog* dialog, const std::filesystem::path& path, HRESULT hr) noexcept
    {
        HWND dialogHwnd = _owner;
        if (dialog)
        {
            wil::com_ptr_nothrow<IOleWindow> oleWindow;
            if (SUCCEEDED(dialog->QueryInterface(__uuidof(IOleWindow), oleWindow.put_void())) && oleWindow)
            {
                HWND window = nullptr;
                if (SUCCEEDED(oleWindow->GetWindow(&window)) && window)
                {
                    dialogHwnd = window;
                }
            }
        }

        if (_options.onRefused)
        {
            _options.onRefused(dialogHwnd, path, hr, _options.refusalContext);
            return;
        }

        try
        {
            wil::unique_hlocal_string systemMessage;
            const DWORD flags = FORMAT_MESSAGE_ALLOCATE_BUFFER | FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS;
            const DWORD chars = FormatMessageW(flags, nullptr, static_cast<DWORD>(hr), 0u, reinterpret_cast<LPWSTR>(systemMessage.put()), 0u, nullptr);

            std::wstring_view osErrorText;
            if (chars > 0u && systemMessage)
            {
                osErrorText = std::wstring_view(systemMessage.get(), chars);
                while (! osErrorText.empty() &&
                       (osErrorText.back() == L'\r' || osErrorText.back() == L'\n' || osErrorText.back() == L' ' || osErrorText.back() == L'\t'))
                {
                    osErrorText.remove_suffix(1u);
                }
            }

            std::wstring body;
            if (_options.errorMessagePrefix && _options.errorMessagePrefix[0] != L'\0')
            {
                body.append(_options.errorMessagePrefix);
            }
            if (! path.empty())
            {
                if (! body.empty())
                    body.append(L"\r\n\r\n");
                body.append(path.native());
            }
            if (! osErrorText.empty())
            {
                if (! body.empty())
                    body.append(L"\r\n\r\n");
                body.append(osErrorText);
            }
            if (body.empty())
            {
                body = std::format(L"0x{:08X}", static_cast<unsigned long>(hr));
            }

            std::wstring caption;
            if (_options.errorCaption && _options.errorCaption[0] != L'\0')
            {
                caption.assign(_options.errorCaption);
            }
            else if (dialogHwnd && IsWindow(dialogHwnd))
            {
                const int len = GetWindowTextLengthW(dialogHwnd);
                if (len > 0)
                {
                    caption.resize(static_cast<size_t>(len) + 1u);
                    const int copied = GetWindowTextW(dialogHwnd, caption.data(), len + 1);
                    caption.resize(copied > 0 ? static_cast<size_t>(copied) : 0u);
                }
            }

            MessageBoxW(dialogHwnd, body.c_str(), caption.empty() ? nullptr : caption.c_str(), MB_OK | MB_ICONERROR);
        }
        catch (const std::bad_alloc&)
        {
            std::terminate();
        }
        catch (const std::exception&)
        {
            // Keep the save dialog responsive even if formatting or displaying an error fails.
        }
    }

    HWND _owner = nullptr;
    GuardedSaveDialogOptions _options{};
    std::atomic<ULONG> _references{1u};
    std::wstring _acceptedPath;
    std::optional<LocalFileVersion> _acceptedVersion;
};
} // namespace Detail

// The caller configures the existing shell dialog and keeps FOS_OVERWRITEPROMPT enabled.
[[nodiscard]] inline HRESULT ShowGuardedSaveDialog(IFileSaveDialog& dialog,
                                                   HWND owner,
                                                   GuardedSaveSelection& selection,
                                                   const GuardedSaveDialogOptions* options = nullptr) noexcept
{
    selection = {};
#ifdef ENABLE_TESTS
    if (Testing::g_failNextGuardedSaveDialogAllocation.exchange(false, std::memory_order_acq_rel))
    {
        return E_OUTOFMEMORY;
    }
#endif
    wil::com_ptr_nothrow<Detail::SaveDestinationEvents> events;
    events.attach(new (std::nothrow) Detail::SaveDestinationEvents(owner, options));
    if (! events)
    {
        return E_OUTOFMEMORY;
    }
    DWORD cookie           = 0;
    const HRESULT adviseHr = dialog.Advise(events.get(), &cookie);
    if (FAILED(adviseHr))
    {
        return adviseHr;
    }
    const auto unadvise = wil::scope_exit([&]() noexcept { static_cast<void>(dialog.Unadvise(cookie)); });

    const HRESULT showHr = dialog.Show(owner);
    if (FAILED(showHr))
    {
        return showHr;
    }
    wil::com_ptr_nothrow<IShellItem> item;
    const HRESULT itemHr = dialog.GetResult(item.put());
    if (FAILED(itemHr) || ! item)
    {
        return FAILED(itemHr) ? itemHr : E_UNEXPECTED;
    }
    wil::unique_cotaskmem_string path;
    const HRESULT nameHr = item->GetDisplayName(SIGDN_FILESYSPATH, path.put());
    if (FAILED(nameHr) || ! path || path.get()[0] == L'\0')
    {
        return FAILED(nameHr) ? nameHr : HRESULT_FROM_WIN32(ERROR_INVALID_NAME);
    }
    try
    {
        selection.path = path.get();
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        return E_FAIL;
    }
    selection.acceptedVersion = events->VersionFor(selection.path);
    return S_OK;
}
} // namespace Common::Files
