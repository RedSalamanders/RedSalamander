#include <algorithm>
#include <array>
#include <chrono>
#include <condition_variable>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <cwctype>
#include <filesystem>
#include <format>
#include <limits>
#include <mutex>
#include <new>
#include <span>
#include <stop_token>
#include <string>
#include <string_view>
#include <system_error>
#include <thread>
#include <utility>
#include <vector>

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#include <oleauto.h>

#ifndef INITGUID
#define INITGUID
#define REDSALAMANDER_UNDEF_INITGUID
#endif
#include <7zip/CPP/7zip/Archive/IArchive.h>
#include <7zip/CPP/7zip/IPassword.h>
#ifdef REDSALAMANDER_UNDEF_INITGUID
#undef INITGUID
#undef REDSALAMANDER_UNDEF_INITGUID
#endif

#pragma warning(push)
// WIL: C4625 (copy ctor deleted), C4626 (copy assign deleted), C5026 (move ctor deleted), C5027 (move assign deleted)
#pragma warning(disable : 4625 4626 5026 5027 28182)
#include <wil/com.h>
#include <wil/resource.h>
#pragma warning(pop)

#pragma warning(push)
// (C6297) Arithmetic overflow. Results might not be an expected value.
// (C28182) Dereferencing NULL pointer.
#pragma warning(disable : 6297 28182)
#include <yyjson.h>
#pragma warning(pop)

#include "FileSystem7z.h"

#include "FileSystem7zResources.h"
#include "Helpers.h"
#include "YyjsonHelpers.h"

#pragma comment(lib, "Ole32.lib")
#pragma comment(lib, "OleAut32.lib")

extern HINSTANCE g_hInstance;

// Module anchor for AcquireModuleReferenceFromAddress — keeps the DLL loaded while extract threads are running.
namespace
{
const int kFileSystem7zModuleAnchor = 0;

[[nodiscard]] const wchar_t* LocalizedPluginName() noexcept
{
    static const std::wstring name = LoadStringResource(g_hInstance, IDS_FILESYSTEM7Z_NAME);
    return name.c_str();
}

[[nodiscard]] const wchar_t* LocalizedPluginDescription() noexcept
{
    static const std::wstring description = LoadStringResource(g_hInstance, IDS_FILESYSTEM7Z_DESCRIPTION);
    return description.c_str();
}

std::wstring Utf16FromMultiByte(std::string_view text, UINT codePage, DWORD flags) noexcept
{
    if (text.empty())
    {
        return {};
    }

    if (text.size() > static_cast<size_t>(std::numeric_limits<int>::max()))
    {
        return {};
    }

    const int required = MultiByteToWideChar(codePage, flags, text.data(), static_cast<int>(text.size()), nullptr, 0);
    if (required <= 0)
    {
        return {};
    }

    std::wstring result(static_cast<size_t>(required), L'\0');
    const int written = MultiByteToWideChar(codePage, flags, text.data(), static_cast<int>(text.size()), result.data(), required);
    if (written != required)
    {
        return {};
    }

    return result;
}

std::optional<std::wstring> TryGetJsonString(yyjson_val* obj, const char* key) noexcept
{
    const Common::Json::MemberResult<std::wstring> value = Common::Json::GetUtf16StringMemberStrict(obj, key, Common::Json::MemberRequirement::Optional);
    return value.HasValue() ? std::optional<std::wstring>{value.value} : std::nullopt;
}

HRESULT
CreateSevenZipItemFileReader(std::wstring archivePath, std::wstring password, uint32_t itemIndex, uint64_t sizeBytes, IFileReader** outReader) noexcept;
} // namespace

// FilesInformation7z

HRESULT STDMETHODCALLTYPE FilesInformation7z::QueryInterface(REFIID riid, void** ppvObject) noexcept
{
    if (ppvObject == nullptr)
    {
        return E_POINTER;
    }

    if (riid == __uuidof(IUnknown) || riid == __uuidof(IFilesInformation))
    {
        *ppvObject = static_cast<IFilesInformation*>(this);
        AddRef();
        return S_OK;
    }

    *ppvObject = nullptr;
    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE FilesInformation7z::AddRef() noexcept
{
    return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
}

ULONG STDMETHODCALLTYPE FilesInformation7z::Release() noexcept
{
    const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
    if (result == 0)
    {
        delete this;
    }
    return result;
}

HRESULT STDMETHODCALLTYPE FilesInformation7z::GetBuffer(FileInfo** ppFileInfo) noexcept
{
    return _packedBuffer.GetBuffer(ppFileInfo);
}

HRESULT STDMETHODCALLTYPE FilesInformation7z::GetBufferSize(unsigned long* pSize) noexcept
{
    return _packedBuffer.GetBufferSize(pSize);
}

HRESULT STDMETHODCALLTYPE FilesInformation7z::GetAllocatedSize(unsigned long* pSize) noexcept
{
    return _packedBuffer.GetAllocatedSize(pSize);
}

HRESULT STDMETHODCALLTYPE FilesInformation7z::GetCount(unsigned long* pCount) noexcept
{
    return _packedBuffer.GetCount(pCount);
}

HRESULT STDMETHODCALLTYPE FilesInformation7z::Get(unsigned long index, FileInfo** ppEntry) noexcept
{
    return _packedBuffer.Get(index, ppEntry);
}

HRESULT FilesInformation7z::BuildFromEntries(std::vector<Entry> entries) noexcept
{
    std::sort(entries.begin(),
              entries.end(),
              [](const Entry& a, const Entry& b)
    {
        const int cmp = OrdinalString::Compare(a.name, b.name, true);
        if (cmp != 0)
        {
            return cmp < 0;
        }

        const bool aDir = (a.attributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
        const bool bDir = (b.attributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
        if (aDir != bDir)
        {
            return aDir;
        }
        return a.sizeBytes < b.sizeBytes;
    });

    return _packedBuffer.Build(entries,
                               [](const Entry& source, FileInfo& entry) noexcept
    {
        entry.FileAttributes = static_cast<unsigned long>(source.attributes);
        entry.EndOfFile      = static_cast<__int64>(source.sizeBytes);
        entry.AllocationSize = static_cast<__int64>(source.sizeBytes);
        entry.CreationTime   = source.lastWriteTime;
        entry.LastAccessTime = source.lastWriteTime;
        entry.LastWriteTime  = source.lastWriteTime;
        entry.ChangeTime     = source.lastWriteTime;
    });
}

// FileSystem7z

FileSystem7z::FileSystem7z()
{
    _metaData.id          = kPluginId;
    _metaData.shortId     = kPluginShortId;
    _metaData.name        = LocalizedPluginName();
    _metaData.description = LocalizedPluginDescription();
    _metaData.author      = kPluginAuthor;
    _metaData.version     = kPluginVersion;

    _configurationJson = "{}";

    _driveFileSystem = L"7z";
}

FileSystem7z::~FileSystem7z()
{
    SecureWipe::SecureClear(_defaultPassword);
    SecureWipe::SecureClear(_password);
    SecureWipe::SecureClear(_indexedPassword);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::QueryInterface(REFIID riid, void** ppvObject) noexcept
{
    if (ppvObject == nullptr)
    {
        return E_POINTER;
    }

    if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileSystem))
    {
        *ppvObject = static_cast<IFileSystem*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemPathCapabilities2))
    {
        *ppvObject = static_cast<IFileSystemPathCapabilities2*>(static_cast<IFileSystem*>(this));
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemRouteCapabilities))
    {
        *ppvObject = static_cast<IFileSystemRouteCapabilities*>(static_cast<FileSystemRouteCapabilitiesBase*>(this));
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemCancellableDirectoryEnumeration))
    {
        *ppvObject = static_cast<IFileSystemCancellableDirectoryEnumeration*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemIO))
    {
        *ppvObject = static_cast<IFileSystemIO*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IInformations))
    {
        *ppvObject = static_cast<IInformations*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(INavigationMenu))
    {
        *ppvObject = static_cast<INavigationMenu*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IDriveInfo))
    {
        *ppvObject = static_cast<IDriveInfo*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemInitialize))
    {
        *ppvObject = static_cast<IFileSystemInitialize*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemDirectoryOperations))
    {
        *ppvObject = static_cast<IFileSystemDirectoryOperations*>(this);
        AddRef();
        return S_OK;
    }

    *ppvObject = nullptr;
    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE FileSystem7z::AddRef() noexcept
{
    return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
}

ULONG STDMETHODCALLTYPE FileSystem7z::Release() noexcept
{
    const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
    if (result == 0)
    {
        delete this;
    }
    return result;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetMetaData(const PluginMetaData** metaData) noexcept
{
    if (metaData == nullptr)
    {
        return E_POINTER;
    }

    *metaData = &_metaData;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetConfigurationSchema(const char** schemaJsonUtf8) noexcept
{
    if (schemaJsonUtf8 == nullptr)
    {
        return E_POINTER;
    }

    *schemaJsonUtf8 = StaticConfigurationSchema();
    return S_OK;
}

const char* GetFileSystem7zStaticConfigurationSchema() noexcept
{
    return FileSystem7z::StaticConfigurationSchema();
}

const char* FileSystem7z::StaticConfigurationSchema() noexcept
{
    return kSchemaJson;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::SetConfiguration(const char* configurationJsonUtf8) noexcept
{
    std::string nextConfiguration = "{}";
    std::wstring nextDefaultPassword;
#ifdef _DEBUG
    unsigned long nextDebugIndexBuildDelayMs = 0u;
#endif

    if (configurationJsonUtf8 != nullptr && configurationJsonUtf8[0] != '\0')
    {
        nextConfiguration                   = configurationJsonUtf8;
        Common::Json::ObjectDocument parsed = Common::Json::ParseObjectDocument(nextConfiguration, YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM);
        if (! parsed)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        constexpr std::array<const char*, 1> secretMembers{{"defaultPassword"}};
        const std::optional<std::string> sanitized = Common::Json::WriteObjectWithoutMembers(parsed, secretMembers);
        if (! sanitized.has_value())
        {
            SecureWipe::SecureClear(nextDefaultPassword);
            return E_OUTOFMEMORY;
        }
        nextConfiguration = sanitized.value();

        const auto password = TryGetJsonString(parsed.root, "defaultPassword");
        if (password.has_value())
        {
            nextDefaultPassword = password.value();
        }

#ifdef _DEBUG
        yyjson_val* debugDelay = yyjson_obj_get(parsed.root, "debugIndexBuildDelayMs");
        if (debugDelay && yyjson_is_uint(debugDelay))
        {
            nextDebugIndexBuildDelayMs = static_cast<unsigned long>(std::min<uint64_t>(yyjson_get_uint(debugDelay), 10'000ull));
        }
#endif
    }

    std::lock_guard lock(_stateMutex);
    SecureWipe::SecureClear(_defaultPassword);
    _defaultPassword   = std::move(nextDefaultPassword);
    _configurationJson = std::move(nextConfiguration);
    SecureWipe::SecureClear(nextDefaultPassword);
#ifdef _DEBUG
    _debugIndexBuildDelayMs = nextDebugIndexBuildDelayMs;
#endif
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetConfiguration(const char** configurationJsonUtf8) noexcept
{
    if (configurationJsonUtf8 == nullptr)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_stateMutex);
    *configurationJsonUtf8 = _configurationJson.c_str();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::SomethingToSave(BOOL* pSomethingToSave) noexcept
{
    if (pSomethingToSave == nullptr)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_stateMutex);
    const bool hasNonDefault = ! _configurationJson.empty() && _configurationJson != "{}";
    *pSomethingToSave        = hasNonDefault ? TRUE : FALSE;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetMenuItems(const NavigationMenuItem** items, unsigned int* count) noexcept
{
    if (items == nullptr || count == nullptr)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_stateMutex);
    const std::wstring archivePath = _archivePath;

    _menuEntries.clear();
    _menuEntryView.clear();

    const std::wstring pluginName = _metaData.name ? _metaData.name : LocalizedPluginName();

    MenuEntry header;
    header.flags = NAV_MENU_ITEM_FLAG_HEADER;
    header.label = pluginName;
    _menuEntries.push_back(std::move(header));

    if (! archivePath.empty())
    {
        MenuEntry mountHeader;
        mountHeader.flags = NAV_MENU_ITEM_FLAG_HEADER;
        mountHeader.label = archivePath;
        _menuEntries.push_back(std::move(mountHeader));
    }

    MenuEntry separator;
    separator.flags = NAV_MENU_ITEM_FLAG_SEPARATOR;
    _menuEntries.push_back(std::move(separator));

    MenuEntry root;
    root.label    = L"/";
    root.path     = L"/";
    root.iconPath = archivePath;
    _menuEntries.push_back(std::move(root));

    _menuEntryView.reserve(_menuEntries.size());
    for (const auto& e : _menuEntries)
    {
        NavigationMenuItem item{};
        item.flags     = e.flags;
        item.label     = e.label.empty() ? nullptr : e.label.c_str();
        item.path      = e.path.empty() ? nullptr : e.path.c_str();
        item.iconPath  = e.iconPath.empty() ? nullptr : e.iconPath.c_str();
        item.commandId = e.commandId;
        _menuEntryView.push_back(item);
    }

    *items = _menuEntryView.empty() ? nullptr : _menuEntryView.data();
    *count = static_cast<unsigned int>(_menuEntryView.size());
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::ExecuteMenuCommand([[maybe_unused]] unsigned int commandId) noexcept
{
    return E_NOTIMPL;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::SetCallback(INavigationMenuCallback* callback, void* cookie) noexcept
{
    std::lock_guard lock(_stateMutex);
    _navigationMenuCallback       = callback;
    _navigationMenuCallbackCookie = callback != nullptr ? cookie : nullptr;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetDriveInfo(const wchar_t* /*path*/, DriveInfo* info) noexcept
{
    if (info == nullptr)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_stateMutex);

    UpdateDriveInfoStringsLocked();

    _driveInfo = {};

    if (! _driveDisplayName.empty())
    {
        _driveInfo.flags       = static_cast<DriveInfoFlags>(_driveInfo.flags | DRIVE_INFO_FLAG_HAS_DISPLAY_NAME);
        _driveInfo.displayName = _driveDisplayName.c_str();
    }

    if (! _driveFileSystem.empty())
    {
        _driveInfo.flags      = static_cast<DriveInfoFlags>(_driveInfo.flags | DRIVE_INFO_FLAG_HAS_FILE_SYSTEM);
        _driveInfo.fileSystem = _driveFileSystem.c_str();
    }

    _driveVolumeLabel.clear();
    if (! _archivePath.empty())
    {
        const std::wstring_view archivePath = _archivePath;
        const size_t lastSlash              = archivePath.find_last_of(L"\\/");
        if (lastSlash == std::wstring_view::npos)
        {
            _driveVolumeLabel.assign(archivePath);
        }
        else if ((lastSlash + 1u) < archivePath.size())
        {
            _driveVolumeLabel.assign(archivePath.substr(lastSlash + 1u));
        }
    }

    if (! _driveVolumeLabel.empty())
    {
        _driveInfo.flags       = static_cast<DriveInfoFlags>(_driveInfo.flags | DRIVE_INFO_FLAG_HAS_VOLUME_LABEL);
        _driveInfo.volumeLabel = _driveVolumeLabel.c_str();
    }

    if (! _archivePath.empty())
    {
        WIN32_FILE_ATTRIBUTE_DATA attributes{};
        if (GetFileAttributesExW(_archivePath.c_str(), GetFileExInfoStandard, &attributes) != 0)
        {
            ULARGE_INTEGER size{};
            size.LowPart  = attributes.nFileSizeLow;
            size.HighPart = attributes.nFileSizeHigh;

            _driveInfo.flags      = static_cast<DriveInfoFlags>(_driveInfo.flags | DRIVE_INFO_FLAG_HAS_TOTAL_BYTES);
            _driveInfo.totalBytes = size.QuadPart;
        }
    }

    *info = _driveInfo;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetDriveMenuItems(const wchar_t* /*path*/, const NavigationMenuItem** items, unsigned int* count) noexcept
{
    if (items == nullptr || count == nullptr)
    {
        return E_POINTER;
    }

    *items = nullptr;
    *count = 0;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::ExecuteDriveMenuCommand(unsigned int /*commandId*/, const wchar_t* /*path*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::Initialize(const wchar_t* rootPath, const char* optionsJsonUtf8) noexcept
{
    if (rootPath == nullptr || rootPath[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    std::wstring normalizedArchivePath;
    {
        std::wstring_view text = Trim(std::wstring_view(rootPath));

        if (text.size() >= 2u && text.front() == L'"' && text.back() == L'"')
        {
            text.remove_prefix(1u);
            text.remove_suffix(1u);
            text = Trim(text);
        }

        if (OrdinalString::StartsWithNoCase(text, L"7z:"))
        {
            text.remove_prefix(3u);
            text = Trim(text);
        }
        else if (OrdinalString::StartsWithNoCase(text, L"file:"))
        {
            text.remove_prefix(5u);
            text = Trim(text);
        }

        const size_t bar = text.find(L'|');
        if (bar != std::wstring_view::npos)
        {
            text = Trim(text.substr(0, bar));
        }

        if (text.empty())
        {
            return E_INVALIDARG;
        }

        normalizedArchivePath.assign(text);
        std::replace(normalizedArchivePath.begin(), normalizedArchivePath.end(), L'/', L'\\');

        while (normalizedArchivePath.size() > 3u && (normalizedArchivePath.back() == L'\\' || normalizedArchivePath.back() == L'/'))
        {
            normalizedArchivePath.pop_back();
        }

        const bool isExtended = normalizedArchivePath.rfind(L"\\\\?\\", 0) == 0 || normalizedArchivePath.rfind(L"\\\\.\\", 0) == 0;
        if (! isExtended)
        {
            const DWORD required = GetFullPathNameW(normalizedArchivePath.c_str(), 0, nullptr, nullptr);
            if (required > 0)
            {
                std::wstring absolute;
                absolute.resize(static_cast<size_t>(required));

                const DWORD written = GetFullPathNameW(normalizedArchivePath.c_str(), required, absolute.data(), nullptr);
                if (written > 0 && written < required)
                {
                    absolute.resize(static_cast<size_t>(written));
                    normalizedArchivePath = std::move(absolute);
                }
            }
        }
    }

    std::lock_guard lock(_stateMutex);

    _archivePath = std::move(normalizedArchivePath);
    SecureWipe::SecureClear(_password);
    _indexGeneration.fetch_add(1u, std::memory_order_acq_rel);

    if (optionsJsonUtf8 && optionsJsonUtf8[0] != '\0')
    {
        const std::string_view utf8(optionsJsonUtf8);
        if (! utf8.empty())
        {
            std::string mutableJson;
            mutableJson.assign(utf8.data(), utf8.size());

            yyjson_read_err err{};
            yyjson_doc* doc = yyjson_read_opts(mutableJson.data(), mutableJson.size(), YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM, nullptr, &err);
            if (doc)
            {
                Common::Json::UniqueDocument docOwner{doc};
                yyjson_val* root = yyjson_doc_get_root(doc);
                if (root && yyjson_is_obj(root))
                {
                    const auto password = TryGetJsonString(root, "password");
                    if (password.has_value())
                    {
                        _password = password.value();
                    }
                }
            }
        }
    }

    if (_password.empty())
    {
        _password = _defaultPassword;
    }

    ClearIndexLocked();
#ifdef _DEBUG
    _debugIndexBuildCount.store(0u, std::memory_order_release);
#endif
    UpdateDriveInfoStringsLocked();
    return S_OK;
}

void FileSystem7z::ClearIndexLocked() noexcept
{
    _indexReady  = false;
    _indexStatus = S_OK;
    _indexedArchivePath.clear();
    SecureWipe::SecureClear(_indexedPassword);
    _entries.clear();
    _children.clear();
}

namespace
{
[[nodiscard]] HRESULT ReportArchiveIndexProgress(IFileSystemDirectoryEnumerationCallback* callback,
                                                 void* cookie,
                                                 uint64_t scannedEntries,
                                                 uint64_t totalEntries) noexcept
{
    if (! callback)
    {
        return S_OK;
    }

    if (FAILED(callback->DirectoryEnumerationProgress(scannedEntries, totalEntries, cookie)))
    {
        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
    }

    BOOL cancel = FALSE;
    if (FAILED(callback->DirectoryEnumerationShouldCancel(&cancel, cookie)) || cancel != FALSE)
    {
        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
    }
    return S_OK;
}
} // namespace

HRESULT FileSystem7z::EnsureIndex(IFileSystemDirectoryEnumerationCallback* callback, void* cookie) noexcept
{
    std::wstring archivePath;
    std::wstring password;
    uint64_t buildGeneration = 0u;
#ifdef _DEBUG
    unsigned long buildDelayMs = 0;
#endif

    for (;;)
    {
        {
            std::unique_lock lock(_stateMutex);

            for (;;)
            {
                if (_archivePath.empty())
                {
                    return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
                }

                const bool matches = _indexReady && EqualsNoCase(_indexedArchivePath, _archivePath) && _indexedPassword == _password;
                if (matches)
                {
                    return _indexStatus;
                }

                if (_indexBuildInProgress)
                {
                    const uint64_t scannedEntries = _indexScannedEntries.load(std::memory_order_acquire);
                    lock.unlock();
                    const HRESULT progressHr = ReportArchiveIndexProgress(callback, cookie, scannedEntries, 0u);
                    lock.lock();
                    if (FAILED(progressHr))
                    {
                        return progressHr;
                    }
                    static_cast<void>(_indexBuildCv.wait_for(lock, std::chrono::milliseconds(25), [&] { return ! _indexBuildInProgress; }));
                    continue;
                }

                archivePath     = _archivePath;
                password        = _password;
                buildGeneration = _indexGeneration.load(std::memory_order_acquire);

                ClearIndexLocked();
                _indexBuildInProgress = true;
                _indexScannedEntries.store(0u, std::memory_order_release);
#ifdef _DEBUG
                buildDelayMs = _debugIndexBuildDelayMs;
                _debugIndexBuildCount.fetch_add(1u, std::memory_order_acq_rel);
#endif
                break;
            }
        }

#ifdef _DEBUG
        HRESULT buildHr = S_OK;
        for (unsigned long elapsedMs = 0u; elapsedMs < buildDelayMs;)
        {
            if (_indexGeneration.load(std::memory_order_acquire) != buildGeneration)
            {
                buildHr = HRESULT_FROM_WIN32(ERROR_CANCELLED);
                break;
            }
            buildHr = ReportArchiveIndexProgress(callback, cookie, 0u, 0u);
            if (FAILED(buildHr))
            {
                break;
            }
            const unsigned long sliceMs = (std::min)(10ul, buildDelayMs - elapsedMs);
            Sleep(sliceMs);
            elapsedMs += sliceMs;
        }
#else
        HRESULT buildHr = S_OK;
#endif

        std::unordered_map<std::wstring, ArchiveEntry> entries;
        std::unordered_map<std::wstring, std::vector<std::wstring>> children;

        if (SUCCEEDED(buildHr))
        {
            buildHr = BuildIndex(archivePath, password, buildGeneration, callback, cookie, entries, children);
        }

        bool restart     = false;
        HRESULT resultHr = buildHr;
        {
            std::lock_guard lock(_stateMutex);

            if (_archivePath.empty())
            {
                resultHr = HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
            }
            else if (_indexGeneration.load(std::memory_order_acquire) != buildGeneration || ! EqualsNoCase(_archivePath, archivePath) || _password != password)
            {
                restart = true;
            }
            else if (buildHr == HRESULT_FROM_WIN32(ERROR_CANCELLED))
            {
                _indexStatus = S_OK;
                _indexReady  = false;
                resultHr     = buildHr;
            }
            else
            {
                _indexStatus = buildHr;
                _indexReady  = true;
                if (SUCCEEDED(buildHr))
                {
                    _entries            = std::move(entries);
                    _children           = std::move(children);
                    _indexedArchivePath = _archivePath;
                    SecureWipe::SecureClear(_indexedPassword);
                    _indexedPassword = _password;
                }

                resultHr = _indexStatus;
            }

            _indexBuildInProgress = false;
        }

        _indexBuildCv.notify_all();
        if (restart)
        {
            SecureWipe::SecureClear(password);
            const HRESULT progressHr = ReportArchiveIndexProgress(callback, cookie, _indexScannedEntries.load(std::memory_order_acquire), 0u);
            if (FAILED(progressHr))
            {
                return progressHr;
            }
            continue;
        }

        SecureWipe::SecureClear(password);
        return resultHr;
    }
}

HRESULT STDMETHODCALLTYPE FileSystem7z::ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept
{
    return ReadDirectoryInfoCancellable(path, nullptr, nullptr, ppFilesInformation);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::ReadDirectoryInfoCancellable(const wchar_t* path,
                                                                     IFileSystemDirectoryEnumerationCallback* callback,
                                                                     void* cookie,
                                                                     IFilesInformation** ppFilesInformation) noexcept
{
    if (ppFilesInformation == nullptr)
    {
        return E_POINTER;
    }

    *ppFilesInformation = nullptr;

    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    const HRESULT idxHr = EnsureIndex(callback, cookie);
    if (FAILED(idxHr))
    {
        return idxHr;
    }

    std::vector<FilesInformation7z::Entry> entries;

    {
        std::lock_guard lock(_stateMutex);
        const std::wstring key = NormalizeInternalPath(path);
        const HRESULT hr       = GetEntriesForDirectory(key, entries);
        if (FAILED(hr))
        {
            return hr;
        }
    }

    auto infoImpl = std::unique_ptr<FilesInformation7z>(new (std::nothrow) FilesInformation7z());
    if (! infoImpl)
    {
        return E_OUTOFMEMORY;
    }

    const HRESULT buildHr = infoImpl->BuildFromEntries(std::move(entries));
    if (FAILED(buildHr))
    {
        return buildHr;
    }

    *ppFilesInformation = infoImpl.release();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetAttributes(const wchar_t* path, unsigned long* fileAttributes) noexcept
{
    if (fileAttributes == nullptr)
    {
        return E_POINTER;
    }

    *fileAttributes = 0;

    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    const HRESULT idxHr = EnsureIndex();
    if (FAILED(idxHr))
    {
        return idxHr;
    }

    std::lock_guard lock(_stateMutex);
    const std::wstring key = NormalizeInternalPath(path);

    if (key.empty())
    {
        *fileAttributes = FILE_ATTRIBUTE_DIRECTORY;
        return S_OK;
    }

    const auto it = _entries.find(key);
    if (it == _entries.end())
    {
        return HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
    }

    *fileAttributes = it->second.isDirectory ? FILE_ATTRIBUTE_DIRECTORY : FILE_ATTRIBUTE_ARCHIVE;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::CreateFileReader(const wchar_t* path, IFileReader** reader) noexcept
{
    if (reader == nullptr)
    {
        return E_POINTER;
    }

    *reader = nullptr;

    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    const HRESULT idxHr = EnsureIndex();
    if (FAILED(idxHr))
    {
        return idxHr;
    }

    std::wstring archivePath;
    std::wstring password;
    uint32_t itemIndex = 0;
    uint64_t sizeBytes = 0;

    {
        std::lock_guard lock(_stateMutex);

        const std::wstring key = NormalizeInternalPath(path);
        if (key.empty())
        {
            return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
        }

        const auto it = _entries.find(key);
        if (it == _entries.end())
        {
            return HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND);
        }

        if (it->second.isDirectory)
        {
            return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
        }

        if (! it->second.itemIndex.has_value())
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        itemIndex   = it->second.itemIndex.value();
        sizeBytes   = static_cast<uint64_t>(it->second.sizeBytes);
        archivePath = _archivePath;
        password    = _password;
    }

    if (archivePath.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
    }

    return CreateSevenZipItemFileReader(std::move(archivePath), std::move(password), itemIndex, sizeBytes, reader);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::CreateFileWriter([[maybe_unused]] const wchar_t* path,
                                                         [[maybe_unused]] FileSystemFlags flags,
                                                         IFileWriter** writer) noexcept
{
    if (writer == nullptr)
    {
        return E_POINTER;
    }

    *writer = nullptr;
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetFileBasicInformation([[maybe_unused]] const wchar_t* path, FileSystemBasicInformation* info) noexcept
{
    if (info == nullptr)
    {
        return E_POINTER;
    }

    if (info->sizeBytes < sizeof(FileSystemBasicInformation))
    {
        return E_INVALIDARG;
    }

    info->creationTime   = 0;
    info->lastAccessTime = 0;
    info->lastWriteTime  = 0;
    info->attributes     = 0;
    FileSystemBasicInformationWithSize::SetSizeIfRequested(*info, UINT64_MAX);

    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    const HRESULT idxHr = EnsureIndex();
    if (FAILED(idxHr))
    {
        return idxHr;
    }

    std::wstring key;
    ArchiveEntry entry{};
    {
        std::lock_guard lock(_stateMutex);

        key = NormalizeInternalPath(path);
        if (key.empty())
        {
            // Root directory.
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        }

        const auto it = _entries.find(key);
        if (it == _entries.end())
        {
            return HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
        }

        entry = it->second;
    }

    // Only file items provide meaningful basic info for cross-FS metadata propagation.
    if (entry.isDirectory)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    if (entry.lastWriteTime == 0)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    info->attributes     = FILE_ATTRIBUTE_NORMAL;
    info->lastWriteTime  = entry.lastWriteTime;
    info->creationTime   = entry.lastWriteTime;
    info->lastAccessTime = entry.lastWriteTime;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::SetFileBasicInformation([[maybe_unused]] const wchar_t* path,
                                                                [[maybe_unused]] const FileSystemBasicInformation* info) noexcept
{
    if (info == nullptr)
    {
        return E_POINTER;
    }

    if (info->sizeBytes != sizeof(FileSystemBasicInformation))
    {
        return E_INVALIDARG;
    }

    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetItemProperties([[maybe_unused]] const wchar_t* path, const char** jsonUtf8) noexcept
{
    if (jsonUtf8 == nullptr)
    {
        return E_POINTER;
    }

    *jsonUtf8 = nullptr;

    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    const HRESULT idxHr = EnsureIndex();
    if (FAILED(idxHr))
    {
        return idxHr;
    }

    std::wstring archivePath;
    std::wstring pluginPath;
    std::wstring name;
    bool isDirectory = false;
    std::optional<uint32_t> itemIndex;
    uint64_t sizeBytes    = 0;
    int64_t lastWriteTime = 0;

    {
        std::lock_guard lock(_stateMutex);

        archivePath = _archivePath;

        const std::wstring key = NormalizeInternalPath(path);
        if (key.empty())
        {
            pluginPath  = L"/";
            name        = L"/";
            isDirectory = true;
        }
        else
        {
            const auto it = _entries.find(key);
            if (it == _entries.end())
            {
                return HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
            }

            pluginPath    = std::wstring(L"/") + key;
            name          = LeafName(key);
            isDirectory   = it->second.isDirectory;
            itemIndex     = it->second.itemIndex;
            sizeBytes     = it->second.sizeBytes;
            lastWriteTime = it->second.lastWriteTime;
        }
    }

    yyjson_mut_doc* doc = yyjson_mut_doc_new(nullptr);
    if (! doc)
    {
        return E_OUTOFMEMORY;
    }
    Common::Json::UniqueMutableDocument docOwner{doc};

    yyjson_mut_val* root = yyjson_mut_obj(doc);
    yyjson_mut_doc_set_root(doc, root);

    yyjson_mut_obj_add_int(doc, root, "version", 1);
    yyjson_mut_obj_add_str(doc, root, "title", "properties");

    yyjson_mut_val* sections = yyjson_mut_arr(doc);
    yyjson_mut_obj_add_val(doc, root, "sections", sections);

    yyjson_mut_val* general = yyjson_mut_obj(doc);
    yyjson_mut_arr_add_val(sections, general);
    yyjson_mut_obj_add_str(doc, general, "title", "general");

    yyjson_mut_val* fields = yyjson_mut_arr(doc);
    yyjson_mut_obj_add_val(doc, general, "fields", fields);

    auto addField = [&](const char* key, const std::string& value)
    {
        yyjson_mut_val* field = yyjson_mut_obj(doc);
        yyjson_mut_obj_add_strcpy(doc, field, "key", key);
        yyjson_mut_obj_add_strncpy(doc, field, "value", value.data(), value.size());
        yyjson_mut_arr_add_val(fields, field);
    };

    addField("name", Utf8FromUtf16(name));
    addField("path", Utf8FromUtf16(pluginPath));
    addField("type", isDirectory ? std::string("directory") : std::string("file"));
    if (! isDirectory)
    {
        addField("sizeBytes", std::format("{}", sizeBytes));
    }
    if (lastWriteTime != 0)
    {
        addField("lastWriteTime", std::format("{}", lastWriteTime));
    }
    if (itemIndex.has_value())
    {
        addField("archiveItemIndex", std::format("{}", itemIndex.value()));
    }
    if (! archivePath.empty())
    {
        addField("archivePath", Utf8FromUtf16(archivePath));
    }
#ifdef _DEBUG
    addField("debugIndexBuildCount", std::format("{}", _debugIndexBuildCount.load(std::memory_order_acquire)));
#endif

    const char* written = yyjson_mut_write(doc, YYJSON_WRITE_NOFLAG, nullptr);
    if (! written)
    {
        return E_OUTOFMEMORY;
    }
    auto freeWritten = wil::scope_exit([&] { free(const_cast<char*>(written)); });

    {
        std::scoped_lock lock(_propertiesMutex);
        _lastPropertiesJson.assign(written);
        *jsonUtf8 = _lastPropertiesJson.c_str();
    }

    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::CreateDirectory(const wchar_t* path) noexcept
{
    if (path == nullptr)
    {
        return E_POINTER;
    }

    if (path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetDirectorySize(
    const wchar_t* path, FileSystemFlags flags, IFileSystemDirectorySizeCallback* callback, void* cookie, FileSystemDirectorySizeResult* result) noexcept
{
    if (path == nullptr || result == nullptr)
    {
        return E_POINTER;
    }

    if (result->sizeBytes != sizeof(FileSystemDirectorySizeResult))
    {
        return E_INVALIDARG;
    }

    result->totalBytes     = 0;
    result->fileCount      = 0;
    result->directoryCount = 0;
    result->status         = S_OK;

    HRESULT hr = EnsureIndex();
    if (FAILED(hr))
    {
        result->status = hr;
        return hr;
    }

    const std::wstring normalizedPath                = NormalizeInternalPath(path);
    const std::wstring searchPrefix                  = normalizedPath.empty() ? L"" : (normalizedPath + L"/");
    const bool recursive                             = (flags & FILESYSTEM_FLAG_RECURSIVE) != 0;
    constexpr unsigned long kProgressIntervalEntries = 100;
    constexpr ULONGLONG kProgressIntervalMs          = 200;

    uint64_t scannedEntries    = 0;
    ULONGLONG lastProgressTime = ::GetTickCount64();

    auto maybeReportProgress = [&](const wchar_t* currentPath) -> bool
    {
        if (callback == nullptr)
        {
            return true;
        }

        const bool entryThreshold = (scannedEntries % kProgressIntervalEntries) == 0;
        const ULONGLONG now       = ::GetTickCount64();
        const bool timeThreshold  = (now - lastProgressTime) >= kProgressIntervalMs;

        if (entryThreshold || timeThreshold)
        {
            lastProgressTime = now;
            const HRESULT progressHr =
                callback->DirectorySizeProgress(scannedEntries, result->totalBytes, result->fileCount, result->directoryCount, currentPath, cookie);
            if (FAILED(progressHr))
            {
                result->status = progressHr;
                return false;
            }

            BOOL cancel            = FALSE;
            const HRESULT cancelHr = callback->DirectorySizeShouldCancel(&cancel, cookie);
            if (FAILED(cancelHr))
            {
                result->status = cancelHr;
                return false;
            }
            if (cancel)
            {
                result->status = HRESULT_FROM_WIN32(ERROR_CANCELLED);
                return false;
            }
        }
        return true;
    };

    struct SizeEntry
    {
        bool isDirectory   = false;
        uint64_t sizeBytes = 0;
    };

    bool rootIsFile       = false;
    uint64_t rootFileSize = 0;
    std::vector<SizeEntry> entries;

    {
        std::scoped_lock lock(_stateMutex);

        // Verify root path exists and classify directory/file root.
        if (! normalizedPath.empty())
        {
            auto it = _entries.find(normalizedPath);
            if (it == _entries.end())
            {
                result->status = HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
                return result->status;
            }
            if (! it->second.isDirectory)
            {
                rootIsFile   = true;
                rootFileSize = it->second.sizeBytes;
            }
        }

        if (! rootIsFile)
        {
            entries.reserve(256);

            for (const auto& [key, entry] : _entries)
            {
                // Skip root itself.
                if (key == normalizedPath)
                {
                    continue;
                }

                // Check if this entry is under the target path.
                bool isChild = false;
                if (normalizedPath.empty())
                {
                    isChild = true; // Root: all entries are descendants.
                }
                else if (key.size() > searchPrefix.size() && key.compare(0, searchPrefix.size(), searchPrefix) == 0)
                {
                    isChild = true;
                }

                if (! isChild)
                {
                    continue;
                }

                // For non-recursive, only count immediate children.
                if (! recursive)
                {
                    const std::wstring_view remainder(key.data() + searchPrefix.size(), key.size() - searchPrefix.size());
                    if (remainder.find(L'/') != std::wstring_view::npos)
                    {
                        continue; // Not an immediate child.
                    }
                }

                SizeEntry e{};
                e.isDirectory = entry.isDirectory;
                e.sizeBytes   = entry.sizeBytes;
                entries.emplace_back(e);
            }
        }
    }

    if (rootIsFile)
    {
        // File root: nothing else to enumerate in archive index.
        result->totalBytes = rootFileSize;
        result->fileCount  = 1;
        scannedEntries     = 1;

        if (callback != nullptr)
        {
            const HRESULT progressHr =
                callback->DirectorySizeProgress(scannedEntries, result->totalBytes, result->fileCount, result->directoryCount, path, cookie);
            if (FAILED(progressHr))
            {
                result->status = progressHr;
                return result->status;
            }

            BOOL cancel            = FALSE;
            const HRESULT cancelHr = callback->DirectorySizeShouldCancel(&cancel, cookie);
            if (FAILED(cancelHr))
            {
                result->status = cancelHr;
                return result->status;
            }
            if (cancel)
            {
                result->status = HRESULT_FROM_WIN32(ERROR_CANCELLED);
                return result->status;
            }

            const HRESULT finalProgressHr =
                callback->DirectorySizeProgress(scannedEntries, result->totalBytes, result->fileCount, result->directoryCount, nullptr, cookie);
            if (FAILED(finalProgressHr))
            {
                result->status = finalProgressHr;
                return result->status;
            }
        }
    }
    else
    {
        for (const SizeEntry& entry : entries)
        {
            ++scannedEntries;

            if (entry.isDirectory)
            {
                ++result->directoryCount;
            }
            else
            {
                ++result->fileCount;
                if ((std::numeric_limits<uint64_t>::max)() - result->totalBytes < entry.sizeBytes)
                {
                    result->status = HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW);
                    return result->status;
                }
                result->totalBytes += entry.sizeBytes;
            }

            if (! maybeReportProgress(path))
            {
                return result->status;
            }
        }
    }

    // Final progress report.
    if (callback != nullptr)
    {
        const HRESULT progressHr =
            callback->DirectorySizeProgress(scannedEntries, result->totalBytes, result->fileCount, result->directoryCount, nullptr, cookie);
        if (FAILED(progressHr))
        {
            result->status = progressHr;
        }
    }

    return result->status;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::CopyItem(const wchar_t* /*sourcePath*/,
                                                 const wchar_t* /*destinationPath*/,
                                                 FileSystemFlags /*flags*/,
                                                 const FileSystemOptions* /*options*/,
                                                 IFileSystemCallback* /*callback*/,
                                                 void* /*cookie*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::MoveItem(const wchar_t* /*sourcePath*/,
                                                 const wchar_t* /*destinationPath*/,
                                                 FileSystemFlags /*flags*/,
                                                 const FileSystemOptions* /*options*/,
                                                 IFileSystemCallback* /*callback*/,
                                                 void* /*cookie*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::DeleteItem(
    const wchar_t* /*path*/, FileSystemFlags /*flags*/, const FileSystemOptions* /*options*/, IFileSystemCallback* /*callback*/, void* /*cookie*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::RenameItem(const wchar_t* /*sourcePath*/,
                                                   const wchar_t* /*destinationPath*/,
                                                   FileSystemFlags /*flags*/,
                                                   const FileSystemOptions* /*options*/,
                                                   IFileSystemCallback* /*callback*/,
                                                   void* /*cookie*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::CopyItems(const wchar_t* const* /*sourcePaths*/,
                                                  unsigned long /*count*/,
                                                  const wchar_t* /*destinationFolder*/,
                                                  FileSystemFlags /*flags*/,
                                                  const FileSystemOptions* /*options*/,
                                                  IFileSystemCallback* /*callback*/,
                                                  void* /*cookie*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::MoveItems(const wchar_t* const* /*sourcePaths*/,
                                                  unsigned long /*count*/,
                                                  const wchar_t* /*destinationFolder*/,
                                                  FileSystemFlags /*flags*/,
                                                  const FileSystemOptions* /*options*/,
                                                  IFileSystemCallback* /*callback*/,
                                                  void* /*cookie*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::DeleteItems(const wchar_t* const* /*paths*/,
                                                    unsigned long /*count*/,
                                                    FileSystemFlags /*flags*/,
                                                    const FileSystemOptions* /*options*/,
                                                    IFileSystemCallback* /*callback*/,
                                                    void* /*cookie*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::RenameItems(const FileSystemRenamePair* /*items*/,
                                                    unsigned long /*count*/,
                                                    FileSystemFlags /*flags*/,
                                                    const FileSystemOptions* /*options*/,
                                                    IFileSystemCallback* /*callback*/,
                                                    void* /*cookie*/) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept
{
    if (jsonUtf8 == nullptr)
    {
        return E_POINTER;
    }
    *jsonUtf8 = nullptr;
    if (path == nullptr || path[0] == L'\0' || operation < FILESYSTEM_COPY || operation > FILESYSTEM_CREATE_DIRECTORY)
    {
        return E_INVALIDARG;
    }

    *jsonUtf8 = kCapabilitiesJson;
    return S_OK;
}

HRESULT FileSystem7z::BuildFileSystemRouteDescriptor(const wchar_t* path, FileSystemOperation operation, FileSystemRouteDescriptor& descriptor) noexcept
{
    static_cast<void>(operation);
    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    descriptor               = {};
    descriptor.providerId    = kPluginId;
    descriptor.pathProfileId = L"7z-archive";
    descriptor.rootId        = L"archive-root";
    // NormalizeInternalPath accepts both spellings, including Windows FolderView joins.
    // Advertise the same separators so transfer preparation extracts only the leaf.
    descriptor.acceptedSeparators  = L"/\\";
    descriptor.availability        = FILESYSTEM_ROUTE_AVAILABLE;
    descriptor.cancellationRoute   = FILESYSTEM_CANCELLATION_BOUNDED;
    descriptor.namespaceKind       = FILESYSTEM_NAMESPACE_PROVIDER_VIRTUAL_FOLDER;
    descriptor.componentComparison = FILESYSTEM_ROUTE_COMPONENT_ORDINAL_CASE_SENSITIVE;
    descriptor.caseOnlyRename      = FILESYSTEM_ROUTE_CASE_ONLY_NOT_APPLICABLE;
    descriptor.propertiesOperation = true;
    descriptor.readOperation       = true;
    descriptor.exportCopyAll       = true;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetTransferHints([[maybe_unused]] const wchar_t* path,
                                                         [[maybe_unused]] FileSystemOperation operationType,
                                                         [[maybe_unused]] FileSystemTransferEndpoint endpoint,
                                                         FileSystemTransferHints* hints) noexcept
{
    if (path == nullptr || path[0] == L'\0' || hints == nullptr)
    {
        return E_INVALIDARG;
    }
    if (hints->sizeBytes < sizeof(FileSystemTransferHints))
    {
        return E_INVALIDARG;
    }

    hints->latencyClass              = FILESYSTEM_TRANSFER_LATENCY_LOCAL;
    hints->flags                     = FILESYSTEM_TRANSFER_HINT_PREFERS_SEQUENTIAL_IO;
    hints->preferredBufferBytes      = 2u * 1024u * 1024u;
    hints->preferredProgressPeriodMs = 200u;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystem7z::GetStorageCharacteristics([[maybe_unused]] const wchar_t* path,
                                                                  FileSystemStorageCharacteristics* characteristics) noexcept
{
    if (path == nullptr || path[0] == L'\0' || characteristics == nullptr)
    {
        return E_INVALIDARG;
    }
    if (characteristics->sizeBytes < sizeof(FileSystemStorageCharacteristics))
    {
        return E_INVALIDARG;
    }

    characteristics->storageKind                  = FILESYSTEM_STORAGE_VIRTUAL;
    characteristics->flags                        = FILESYSTEM_STORAGE_FLAG_PREFERS_SEQUENTIAL_IO;
    characteristics->queueDepthHint               = 1u;
    characteristics->preferredCopyMoveConcurrency = 1u;
    characteristics->preferredDeleteConcurrency   = 1u;
    return S_OK;
}

std::wstring_view FileSystem7z::Trim(std::wstring_view text) noexcept
{
    while (! text.empty() && std::iswspace(static_cast<wint_t>(text.front())) != 0)
    {
        text.remove_prefix(1);
    }
    while (! text.empty() && std::iswspace(static_cast<wint_t>(text.back())) != 0)
    {
        text.remove_suffix(1);
    }
    return text;
}

bool FileSystem7z::EqualsNoCase(std::wstring_view a, std::wstring_view b) noexcept
{
    if (a.size() != b.size())
    {
        return false;
    }

    if (a.size() > static_cast<size_t>(std::numeric_limits<int>::max()))
    {
        return false;
    }

    return OrdinalString::EqualsNoCase(a, b);
}

std::string FileSystem7z::Utf8FromUtf16(std::wstring_view text) noexcept
{
    return Common::Strings::Utf8FromUtf16StrictOrEmpty(text);
}

std::wstring FileSystem7z::Utf16FromUtf8OrAcp(std::string_view text) noexcept
{
    std::wstring utf8 = Utf16FromMultiByte(text, CP_UTF8, MB_ERR_INVALID_CHARS);
    if (! utf8.empty())
    {
        return utf8;
    }

    return Utf16FromMultiByte(text, CP_ACP, 0);
}

std::wstring FileSystem7z::NormalizeInternalPath(std::wstring_view path) noexcept
{
    std::wstring normalized(path);
    std::replace(normalized.begin(), normalized.end(), L'\\', L'/');

    if (normalized == L"/")
    {
        return {};
    }

    while (! normalized.empty() && normalized.front() == L'/')
    {
        normalized.erase(normalized.begin());
    }

    while (! normalized.empty() && normalized.back() == L'/')
    {
        normalized.pop_back();
    }

    return normalized;
}

std::wstring FileSystem7z::NormalizeArchiveEntryKey(std::wstring_view path) noexcept
{
    std::wstring key(path);
    key = std::wstring(Trim(key));
    std::replace(key.begin(), key.end(), L'\\', L'/');

    if (key.empty())
    {
        return {};
    }

    if (key.size() >= 2u && key[0] == L'/' && key[1] == L'/')
    {
        return {};
    }

    if (key.size() >= 2u && key[1] == L':')
    {
        return {};
    }

    while (! key.empty() && key.front() == L'/')
    {
        key.erase(key.begin());
    }

    while (key.rfind(L"./", 0) == 0)
    {
        key.erase(0, 2);
    }

    while (! key.empty() && key.back() == L'/')
    {
        key.pop_back();
    }

    size_t start = 0;
    while (start <= key.size())
    {
        const size_t slash = key.find(L'/', start);
        const size_t end   = slash == std::wstring::npos ? key.size() : slash;
        const std::wstring_view component(key.data() + start, end - start);
        if (component.empty() || component == L"." || component == L".." || component.find(L':') != std::wstring_view::npos ||
            component.find(L'\0') != std::wstring_view::npos)
        {
            return {};
        }

        if (slash == std::wstring::npos)
        {
            break;
        }

        start = slash + 1u;
    }

    return key;
}

std::wstring FileSystem7z::ParentKey(std::wstring_view key) noexcept
{
    const size_t pos = key.find_last_of(L'/');
    if (pos == std::wstring_view::npos)
    {
        return {};
    }
    return std::wstring(key.substr(0, pos));
}

std::wstring FileSystem7z::LeafName(std::wstring_view key) noexcept
{
    const size_t pos = key.find_last_of(L'/');
    if (pos == std::wstring_view::npos)
    {
        return std::wstring(key);
    }
    return std::wstring(key.substr(pos + 1));
}

bool FileSystem7z::TryParseModifiedLocalTime(std::wstring_view text, int64_t& outFileTimeUtc) noexcept
{
    outFileTimeUtc = 0;

    text = Trim(text);
    if (text.empty())
    {
        return false;
    }

    const auto parseUInt = [](std::wstring_view& rest, uint32_t& value) noexcept -> bool
    {
        value = 0;

        if (rest.empty())
        {
            return false;
        }

        uint32_t v    = 0;
        size_t digits = 0;
        while (! rest.empty())
        {
            const wchar_t ch = rest.front();
            if (ch < L'0' || ch > L'9')
            {
                break;
            }

            const uint32_t digit = static_cast<uint32_t>(ch - L'0');
            if (v > (std::numeric_limits<uint32_t>::max() - digit) / 10u)
            {
                return false;
            }

            v = (v * 10u) + digit;
            rest.remove_prefix(1);
            ++digits;
        }

        if (digits == 0)
        {
            return false;
        }

        value = v;
        return true;
    };

    const auto consumeChar = [](std::wstring_view& rest, wchar_t expected) noexcept -> bool
    {
        if (rest.empty() || rest.front() != expected)
        {
            return false;
        }

        rest.remove_prefix(1);
        return true;
    };

    const auto consumeWhitespaceOrT = [](std::wstring_view& rest) noexcept -> bool
    {
        if (! rest.empty() && rest.front() == L'T')
        {
            rest.remove_prefix(1);
            return true;
        }

        size_t consumed = 0;
        while (! rest.empty() && std::iswspace(static_cast<wint_t>(rest.front())) != 0)
        {
            rest.remove_prefix(1);
            ++consumed;
        }

        return consumed > 0;
    };

    uint32_t year   = 0;
    uint32_t month  = 0;
    uint32_t day    = 0;
    uint32_t hour   = 0;
    uint32_t minute = 0;
    uint32_t second = 0;

    std::wstring_view rest = text;
    if (! parseUInt(rest, year) || ! consumeChar(rest, L'-') || ! parseUInt(rest, month) || ! consumeChar(rest, L'-') || ! parseUInt(rest, day) ||
        ! consumeWhitespaceOrT(rest) || ! parseUInt(rest, hour) || ! consumeChar(rest, L':') || ! parseUInt(rest, minute) || ! consumeChar(rest, L':') ||
        ! parseUInt(rest, second))
    {
        return false;
    }

    rest = Trim(rest);
    if (! rest.empty())
    {
        return false;
    }

    if (year < 1601u || year > static_cast<uint32_t>(std::numeric_limits<WORD>::max()))
    {
        return false;
    }
    if (month < 1u || month > 12u || day < 1u || day > 31u)
    {
        return false;
    }
    if (hour > 23u || minute > 59u || second > 59u)
    {
        return false;
    }

    SYSTEMTIME local{};
    local.wYear   = static_cast<WORD>(year);
    local.wMonth  = static_cast<WORD>(month);
    local.wDay    = static_cast<WORD>(day);
    local.wHour   = static_cast<WORD>(hour);
    local.wMinute = static_cast<WORD>(minute);
    local.wSecond = static_cast<WORD>(second);

    SYSTEMTIME utc{};
    if (TzSpecificLocalTimeToSystemTime(nullptr, &local, &utc) == 0)
    {
        utc = local;
    }

    FILETIME ft{};
    if (SystemTimeToFileTime(&utc, &ft) == 0)
    {
        return false;
    }

    ULARGE_INTEGER uli{};
    uli.LowPart    = ft.dwLowDateTime;
    uli.HighPart   = ft.dwHighDateTime;
    outFileTimeUtc = static_cast<int64_t>(uli.QuadPart);
    return true;
}

void FileSystem7z::UpdateDriveInfoStringsLocked() noexcept
{
    _driveFileSystem  = L"7z";
    _driveDisplayName = _archivePath.empty() ? std::wstring(L"7z") : _archivePath;
}

HRESULT FileSystem7z::GetEntriesForDirectory(std::wstring_view dirKey, std::vector<FilesInformation7z::Entry>& out) const noexcept
{
    out.clear();

    if (! dirKey.empty())
    {
        const auto it = _entries.find(std::wstring(dirKey));
        if (it == _entries.end() || ! it->second.isDirectory)
        {
            return HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
        }
    }

    const auto it = _children.find(std::wstring(dirKey));
    if (it == _children.end())
    {
        return S_OK;
    }

    const std::vector<std::wstring>& children = it->second;

    out.reserve(children.size());

    for (const auto& childKey : children)
    {
        const auto entryIt = _entries.find(childKey);
        if (entryIt == _entries.end())
        {
            continue;
        }

        FilesInformation7z::Entry e{};
        e.name          = LeafName(childKey);
        e.attributes    = entryIt->second.isDirectory ? FILE_ATTRIBUTE_DIRECTORY : FILE_ATTRIBUTE_ARCHIVE;
        e.sizeBytes     = entryIt->second.sizeBytes;
        e.lastWriteTime = entryIt->second.lastWriteTime;
        out.emplace_back(std::move(e));
    }

    return S_OK;
}

namespace
{
std::wstring GetModuleFileNameString(HMODULE module) noexcept
{
    std::wstring buffer;
    buffer.resize(MAX_PATH);

    for (;;)
    {
        const DWORD length = GetModuleFileNameW(module, buffer.data(), static_cast<DWORD>(buffer.size()));
        if (length == 0)
        {
            return {};
        }

        if (length < buffer.size())
        {
            buffer.resize(length);
            return buffer;
        }

        if (buffer.size() >= 32768u)
        {
            return {};
        }

        buffer.resize(buffer.size() * 2u);
    }
}

std::filesystem::path GetModuleDirectory(HMODULE module) noexcept
{
    const std::wstring pathText = GetModuleFileNameString(module);
    if (pathText.empty())
    {
        return {};
    }
    return std::filesystem::path(pathText).parent_path();
}

std::filesystem::path GetThisModuleDirectory() noexcept
{
    HMODULE module = nullptr;
    const BOOL ok  = GetModuleHandleExW(
        GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS | GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT, reinterpret_cast<LPCWSTR>(&GetThisModuleDirectory), &module);
    if (ok == 0 || module == nullptr)
    {
        return {};
    }
    return GetModuleDirectory(module);
}

struct SevenZipExports
{
    wil::unique_hmodule module;
    Func_CreateObject createObject               = nullptr;
    Func_GetNumberOfFormats getNumberOfFormats   = nullptr;
    Func_GetHandlerProperty2 getHandlerProperty2 = nullptr;
};

HRESULT LoadSevenZipExports(SevenZipExports& out) noexcept
{
    if (out.module && out.createObject && out.getNumberOfFormats && out.getHandlerProperty2)
    {
        return S_OK;
    }

    out.module.reset();
    out.createObject        = nullptr;
    out.getNumberOfFormats  = nullptr;
    out.getHandlerProperty2 = nullptr;

    const std::filesystem::path moduleDir = GetThisModuleDirectory();
    if (moduleDir.empty())
    {
        Debug::Error(L"Failed to determine module directory for locating 7zip.dll.");
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    const std::filesystem::path pluginDir(moduleDir / L"7zip.dll");

    wil::unique_hmodule module(LoadLibrary(pluginDir.c_str()));
    if (! module)
    {
        auto lastError = Debug::ErrorWithLastError(L"7zip.dll not found in plugin directory");
        return HRESULT_FROM_WIN32(lastError);
    }

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createObject        = reinterpret_cast<Func_CreateObject>(GetProcAddress(module.get(), "CreateObject"));
    const auto getNumberOfFormats  = reinterpret_cast<Func_GetNumberOfFormats>(GetProcAddress(module.get(), "GetNumberOfFormats"));
    const auto getHandlerProperty2 = reinterpret_cast<Func_GetHandlerProperty2>(GetProcAddress(module.get(), "GetHandlerProperty2"));
#pragma warning(pop)

    if (! createObject || ! getNumberOfFormats || ! getHandlerProperty2)
    {
        Debug::Error(L"7zip.dll is missing required exports.");
        return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
    }

    out.module              = std::move(module);
    out.createObject        = createObject;
    out.getNumberOfFormats  = getNumberOfFormats;
    out.getHandlerProperty2 = getHandlerProperty2;
    return S_OK;
}

class SevenZipLibrary final
{
public:
    HRESULT EnsureLoaded() noexcept
    {
        std::lock_guard lock(_mutex);
        if (_loaded)
        {
            return _loadStatus;
        }

        _loadStatus = LoadSevenZipExports(_exports);
        _loaded     = true;
        return _loadStatus;
    }

    const SevenZipExports& Exports() const noexcept
    {
        return _exports;
    }

private:
    std::mutex _mutex;
    bool _loaded        = false;
    HRESULT _loadStatus = E_FAIL;
    SevenZipExports _exports;
};

SevenZipLibrary& GetSevenZipLibrary() noexcept
{
    static SevenZipLibrary library;
    return library;
}

class SevenZipFileInStream final : public IInStream, public IStreamGetSize
{
public:
    static HRESULT Create(std::wstring_view path, wil::com_ptr_nothrow<IInStream>& out) noexcept
    {
        out.reset();

        if (path.empty())
        {
            return E_INVALIDARG;
        }

        wil::unique_handle file(CreateFileW(
            path.data(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
        if (! file)
        {
            const DWORD lastError = GetLastError();
            return HRESULT_FROM_WIN32(lastError != 0 ? lastError : ERROR_FILE_NOT_FOUND);
        }

        LARGE_INTEGER fileSize{};
        if (GetFileSizeEx(file.get(), &fileSize) == 0)
        {
            const DWORD lastError = GetLastError();
            return HRESULT_FROM_WIN32(lastError != 0 ? lastError : ERROR_GEN_FAILURE);
        }

        if (fileSize.QuadPart < 0)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        auto* impl = new (std::nothrow) SevenZipFileInStream(std::move(file), static_cast<uint64_t>(fileSize.QuadPart));
        if (! impl)
        {
            return E_OUTOFMEMORY;
        }

        out.attach(impl);
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID iid, void** outObject) noexcept override
    {
        if (outObject == nullptr)
        {
            return E_POINTER;
        }

        *outObject = nullptr;

        if (iid == IID_IUnknown)
        {
            *outObject = static_cast<IInStream*>(this);
        }
        else if (iid == IID_ISequentialInStream)
        {
            *outObject = static_cast<ISequentialInStream*>(this);
        }
        else if (iid == IID_IInStream)
        {
            *outObject = static_cast<IInStream*>(this);
        }
        else if (iid == IID_IStreamGetSize)
        {
            *outObject = static_cast<IStreamGetSize*>(this);
        }
        else
        {
            return E_NOINTERFACE;
        }

        AddRef();
        return S_OK;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (result == 0)
        {
            delete this;
        }
        return result;
    }

    HRESULT STDMETHODCALLTYPE Read(void* data, UInt32 size, UInt32* processedSize) noexcept override
    {
        if (processedSize == nullptr)
        {
            return E_POINTER;
        }

        *processedSize = 0;
        if (size == 0)
        {
            return S_OK;
        }

        DWORD bytesRead = 0;
        const BOOL ok   = ReadFile(_file.get(), data, size, &bytesRead, nullptr);
        *processedSize  = static_cast<UInt32>(bytesRead);
        if (ok == 0)
        {
            const DWORD lastError = GetLastError();
            return HRESULT_FROM_WIN32(lastError != 0 ? lastError : ERROR_READ_FAULT);
        }
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Seek(Int64 offset, UInt32 seekOrigin, UInt64* newPosition) noexcept override
    {
        DWORD method = FILE_BEGIN;

        switch (seekOrigin)
        {
            case 0: method = FILE_BEGIN; break;
            case 1: method = FILE_CURRENT; break;
            case 2: method = FILE_END; break;
            default: return STG_E_INVALIDFUNCTION;
        }

        LARGE_INTEGER distance{};
        distance.QuadPart = offset;

        LARGE_INTEGER pos{};
        if (SetFilePointerEx(_file.get(), distance, &pos, method) == 0)
        {
            const DWORD lastError = GetLastError();
            return HRESULT_FROM_WIN32(lastError != 0 ? lastError : ERROR_SEEK);
        }

        if (newPosition)
        {
            *newPosition = static_cast<UInt64>(pos.QuadPart);
        }
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetSize(UInt64* size) noexcept override
    {
        if (size == nullptr)
        {
            return E_POINTER;
        }

        *size = static_cast<UInt64>(_sizeBytes);
        return S_OK;
    }

private:
    SevenZipFileInStream(wil::unique_handle file, uint64_t sizeBytes) noexcept : _file(std::move(file)), _sizeBytes(sizeBytes)
    {
    }

    ~SevenZipFileInStream() = default;

    std::atomic_ulong _refCount{1};
    wil::unique_handle _file;
    uint64_t _sizeBytes = 0;
};

class SevenZipOpenCallback final : public IArchiveOpenCallback, public IArchiveOpenVolumeCallback, public ICryptoGetTextPassword, public ICryptoGetTextPassword2
{
public:
    SevenZipOpenCallback(std::wstring archivePath,
                         std::wstring password,
                         IFileSystemDirectoryEnumerationCallback* enumerationCallback,
                         void* enumerationCookie,
                         const std::atomic<uint64_t>* generation,
                         uint64_t expectedGeneration)
        : _archivePath(std::move(archivePath)),
          _password(std::move(password)),
          _enumerationCallback(enumerationCallback),
          _enumerationCookie(enumerationCookie),
          _generation(generation),
          _expectedGeneration(expectedGeneration)
    {
    }

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID iid, void** outObject) noexcept override
    {
        if (outObject == nullptr)
        {
            return E_POINTER;
        }

        *outObject = nullptr;

        if (iid == IID_IUnknown)
        {
            *outObject = static_cast<IArchiveOpenCallback*>(this);
        }
        else if (iid == IID_IArchiveOpenCallback)
        {
            *outObject = static_cast<IArchiveOpenCallback*>(this);
        }
        else if (iid == IID_IArchiveOpenVolumeCallback)
        {
            *outObject = static_cast<IArchiveOpenVolumeCallback*>(this);
        }
        else if (iid == IID_ICryptoGetTextPassword)
        {
            *outObject = static_cast<ICryptoGetTextPassword*>(this);
        }
        else if (iid == IID_ICryptoGetTextPassword2)
        {
            *outObject = static_cast<ICryptoGetTextPassword2*>(this);
        }
        else
        {
            return E_NOINTERFACE;
        }

        AddRef();
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetProperty(PROPID propID, PROPVARIANT* value) noexcept override
    {
        if (value == nullptr)
        {
            return E_POINTER;
        }

        static_cast<void>(PropVariantClear(value));

        if (propID == kpidName)
        {
            value->vt      = VT_BSTR;
            value->bstrVal = SysAllocString(_archivePath.c_str());
            if (! value->bstrVal)
            {
                value->vt = VT_EMPTY;
                return E_OUTOFMEMORY;
            }
            return S_OK;
        }

        value->vt = VT_EMPTY;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetStream(const wchar_t* name, IInStream** inStream) noexcept override
    {
        if (inStream == nullptr)
        {
            return E_POINTER;
        }

        *inStream = nullptr;

        if (name == nullptr || name[0] == L'\0')
        {
            return HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND);
        }

        std::wstring volumePath;
        std::filesystem::path path(name);
        if (path.is_relative())
        {
            path = std::filesystem::path(_archivePath).parent_path() / path;
        }
        volumePath = path.wstring();

        wil::com_ptr_nothrow<IInStream> stream;
        const HRESULT hr = SevenZipFileInStream::Create(volumePath, stream);
        if (FAILED(hr))
        {
            return hr;
        }

        // COM ownership transfer to the caller via the out-param.
        *inStream = stream.detach();
        return S_OK;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (result == 0)
        {
            delete this;
        }
        return result;
    }

    HRESULT STDMETHODCALLTYPE SetTotal(const UInt64* /*files*/, const UInt64* /*bytes*/) noexcept override
    {
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE SetCompleted(const UInt64* files, const UInt64* /*bytes*/) noexcept override
    {
        if (_generation && _generation->load(std::memory_order_acquire) != _expectedGeneration)
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }
        return ReportArchiveIndexProgress(_enumerationCallback, _enumerationCookie, files ? *files : 0u, 0u);
    }

    HRESULT STDMETHODCALLTYPE CryptoGetTextPassword(BSTR* password) noexcept override
    {
        if (password == nullptr)
        {
            return E_POINTER;
        }

        *password = nullptr;
        if (_password.empty())
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_PASSWORD);
        }

        const UINT length = static_cast<UINT>(std::min<size_t>(_password.size(), std::numeric_limits<UINT>::max()));
        BSTR allocated    = SysAllocStringLen(_password.data(), length);
        if (! allocated)
        {
            return E_OUTOFMEMORY;
        }

        *password = allocated;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE CryptoGetTextPassword2(Int32* passwordIsDefined, BSTR* password) noexcept override
    {
        if (passwordIsDefined == nullptr || password == nullptr)
        {
            return E_POINTER;
        }

        *password = nullptr;

        if (_password.empty())
        {
            *passwordIsDefined = 0;
            return S_OK;
        }

        *passwordIsDefined = 1;

        const UINT length = static_cast<UINT>(std::min<size_t>(_password.size(), std::numeric_limits<UINT>::max()));
        BSTR allocated    = SysAllocStringLen(_password.data(), length);
        if (! allocated)
        {
            return E_OUTOFMEMORY;
        }

        *password = allocated;
        return S_OK;
    }

private:
    ~SevenZipOpenCallback()
    {
        SecureWipe::SecureClear(_password);
    }

    std::atomic_ulong _refCount{1};
    std::wstring _archivePath;
    std::wstring _password;
    IFileSystemDirectoryEnumerationCallback* _enumerationCallback = nullptr;
    void* _enumerationCookie                                      = nullptr;
    const std::atomic<uint64_t>* _generation                      = nullptr;
    uint64_t _expectedGeneration                                  = 0u;
};

std::wstring PropVariantToWideString(const PROPVARIANT& value) noexcept
{
    if (value.vt == VT_BSTR && value.bstrVal)
    {
        const UINT length = SysStringLen(value.bstrVal);
        return std::wstring(value.bstrVal, value.bstrVal + length);
    }
    if (value.vt == VT_LPWSTR && value.pwszVal)
    {
        return std::wstring(value.pwszVal);
    }
    return {};
}

std::optional<GUID> PropVariantToGuidBinaryBstr(const PROPVARIANT& value) noexcept
{
    if (value.vt != VT_BSTR || ! value.bstrVal)
    {
        return std::nullopt;
    }

    const UINT bytes = SysStringByteLen(value.bstrVal);
    if (bytes != sizeof(GUID))
    {
        return std::nullopt;
    }

    GUID guid{};
    std::memcpy(&guid, value.bstrVal, sizeof(guid));
    return guid;
}

bool ExtensionListContains(std::wstring_view list, std::wstring_view extensionNoDotLower) noexcept
{
    if (list.empty() || extensionNoDotLower.empty())
    {
        return false;
    }

    size_t pos = 0;
    while (pos < list.size())
    {
        while (pos < list.size() && std::iswspace(static_cast<wint_t>(list[pos])) != 0)
        {
            ++pos;
        }

        const size_t start = pos;
        while (pos < list.size() && std::iswspace(static_cast<wint_t>(list[pos])) == 0)
        {
            ++pos;
        }

        if (start == pos)
        {
            break;
        }

        std::wstring_view token(list.data() + start, pos - start);
        while (! token.empty() && token.front() == L'.')
        {
            token.remove_prefix(1);
        }

        if (token.empty() || token.size() != extensionNoDotLower.size())
        {
            continue;
        }

        if (OrdinalString::EqualsNoCase(token, extensionNoDotLower))
        {
            return true;
        }
    }

    return false;
}

std::wstring GetArchiveExtensionNoDotLower(std::wstring_view archivePath) noexcept
{
    std::wstring ext = std::filesystem::path(std::wstring(archivePath)).extension().wstring();
    if (ext.empty())
    {
        return {};
    }

    if (ext.front() == L'.')
    {
        ext.erase(ext.begin());
    }

    std::transform(ext.begin(), ext.end(), ext.begin(), [](wchar_t ch) { return static_cast<wchar_t>(std::towlower(static_cast<wint_t>(ch))); });
    return ext;
}

std::optional<GUID> TryGetFormatClassIdForExtension(const SevenZipExports& api, std::wstring_view extensionNoDotLower) noexcept
{
    if (! api.getNumberOfFormats || ! api.getHandlerProperty2)
    {
        return std::nullopt;
    }

    UInt32 numFormats     = 0;
    const HRESULT countHr = api.getNumberOfFormats(&numFormats);
    if (FAILED(countHr))
    {
        return std::nullopt;
    }

    for (UInt32 i = 0; i < numFormats; ++i)
    {
        PROPVARIANT extVar{};
        PropVariantInit(&extVar);
        extVar.vt  = VT_EMPTY;
        HRESULT hr = api.getHandlerProperty2(i, NArchive::NHandlerPropID::kExtension, &extVar);
        if (FAILED(hr))
        {
            continue;
        }
        auto clearExt              = wil::scope_exit([&] { PropVariantClear(&extVar); });
        const std::wstring extList = PropVariantToWideString(extVar);

        PROPVARIANT addExtVar{};
        PropVariantInit(&addExtVar);
        addExtVar.vt                  = VT_EMPTY;
        hr                            = api.getHandlerProperty2(i, NArchive::NHandlerPropID::kAddExtension, &addExtVar);
        const bool hasAddExt          = SUCCEEDED(hr);
        auto clearAddExt              = wil::scope_exit([&]
        {
            if (hasAddExt)
            {
                PropVariantClear(&addExtVar);
            }
        });
        const std::wstring addExtList = hasAddExt ? PropVariantToWideString(addExtVar) : std::wstring();

        if (! ExtensionListContains(extList, extensionNoDotLower) && ! ExtensionListContains(addExtList, extensionNoDotLower))
        {
            continue;
        }

        PROPVARIANT clsidVar{};
        PropVariantInit(&clsidVar);
        clsidVar.vt = VT_EMPTY;
        hr          = api.getHandlerProperty2(i, NArchive::NHandlerPropID::kClassID, &clsidVar);
        if (FAILED(hr))
        {
            continue;
        }
        auto clearClsid = wil::scope_exit([&] { PropVariantClear(&clsidVar); });
        const auto guid = PropVariantToGuidBinaryBstr(clsidVar);
        if (guid.has_value())
        {
            return guid;
        }
    }

    return std::nullopt;
}

HRESULT CreateAndOpenArchive(const SevenZipExports& api,
                             const GUID& classId,
                             std::wstring_view archivePath,
                             std::wstring_view password,
                             IFileSystemDirectoryEnumerationCallback* enumerationCallback,
                             void* enumerationCookie,
                             const std::atomic<uint64_t>* generation,
                             uint64_t expectedGeneration,
                             wil::com_ptr_nothrow<IInArchive>& outArchive,
                             wil::com_ptr_nothrow<IInStream>& outStream,
                             wil::com_ptr_nothrow<IArchiveOpenCallback>& outOpenCallback) noexcept
{
    outArchive.reset();
    outStream.reset();
    outOpenCallback.reset();

    if (! api.createObject)
    {
        return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
    }

    wil::com_ptr_nothrow<IInArchive> archive;
    HRESULT hr = api.createObject(&classId, &IID_IInArchive, archive.put_void());
    if (FAILED(hr) || ! archive)
    {
        return FAILED(hr) ? hr : E_NOINTERFACE;
    }

    wil::com_ptr_nothrow<IInStream> stream;
    hr = SevenZipFileInStream::Create(archivePath, stream);
    if (FAILED(hr))
    {
        return hr;
    }

    auto* callbackImpl = new (std::nothrow)
        SevenZipOpenCallback(std::wstring(archivePath), std::wstring(password), enumerationCallback, enumerationCookie, generation, expectedGeneration);
    if (! callbackImpl)
    {
        return E_OUTOFMEMORY;
    }

    wil::com_ptr_nothrow<IArchiveOpenCallback> callback;
    callback.attach(callbackImpl);

    hr = archive->Open(stream.get(), nullptr, callback.get());
    if (FAILED(hr))
    {
        return hr;
    }

    outArchive      = std::move(archive);
    outStream       = std::move(stream);
    outOpenCallback = std::move(callback);
    return S_OK;
}

HRESULT OpenArchiveAuto(const SevenZipExports& api,
                        std::wstring_view archivePath,
                        std::wstring_view password,
                        wil::com_ptr_nothrow<IInArchive>& outArchive,
                        wil::com_ptr_nothrow<IInStream>& outStream,
                        wil::com_ptr_nothrow<IArchiveOpenCallback>& outOpenCallback,
                        IFileSystemDirectoryEnumerationCallback* enumerationCallback = nullptr,
                        void* enumerationCookie                                      = nullptr,
                        const std::atomic<uint64_t>* generation                      = nullptr,
                        uint64_t expectedGeneration                                  = 0u) noexcept
{
    outArchive.reset();
    outStream.reset();
    outOpenCallback.reset();

    const std::wstring extNoDotLower = GetArchiveExtensionNoDotLower(archivePath);
    if (! extNoDotLower.empty())
    {
        const auto clsid = TryGetFormatClassIdForExtension(api, extNoDotLower);
        if (clsid.has_value())
        {
            const HRESULT hr = CreateAndOpenArchive(api,
                                                    clsid.value(),
                                                    archivePath,
                                                    password,
                                                    enumerationCallback,
                                                    enumerationCookie,
                                                    generation,
                                                    expectedGeneration,
                                                    outArchive,
                                                    outStream,
                                                    outOpenCallback);
            if (SUCCEEDED(hr))
            {
                return S_OK;
            }
        }
    }

    if (! api.getNumberOfFormats || ! api.getHandlerProperty2)
    {
        return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
    }

    UInt32 numFormats = 0;
    HRESULT hr        = api.getNumberOfFormats(&numFormats);
    if (FAILED(hr))
    {
        return hr;
    }

    HRESULT lastError = HRESULT_FROM_WIN32(ERROR_INVALID_DATA);

    for (UInt32 i = 0; i < numFormats; ++i)
    {
        PROPVARIANT clsidVar{};
        PropVariantInit(&clsidVar);
        clsidVar.vt = VT_EMPTY;

        hr = api.getHandlerProperty2(i, NArchive::NHandlerPropID::kClassID, &clsidVar);
        if (FAILED(hr))
        {
            continue;
        }

        auto clearClsid    = wil::scope_exit([&] { PropVariantClear(&clsidVar); });
        const auto classId = PropVariantToGuidBinaryBstr(clsidVar);
        if (! classId.has_value())
        {
            continue;
        }

        lastError = CreateAndOpenArchive(api,
                                         classId.value(),
                                         archivePath,
                                         password,
                                         enumerationCallback,
                                         enumerationCookie,
                                         generation,
                                         expectedGeneration,
                                         outArchive,
                                         outStream,
                                         outOpenCallback);
        if (SUCCEEDED(lastError))
        {
            return S_OK;
        }
    }

    return lastError;
}

#if defined(_DEBUG)
std::atomic_bool g_debugForceSevenZipExtractPipelineForSelfTest{false};
#endif

class SevenZipItemFileReader final : public IFileReader
{
public:
    static HRESULT Create(std::wstring archivePath, std::wstring password, uint32_t itemIndex, uint64_t sizeBytes, IFileReader** outReader) noexcept
    {
        if (outReader == nullptr)
        {
            return E_POINTER;
        }

        *outReader = nullptr;

        auto* impl = new (std::nothrow) SevenZipItemFileReader(std::move(archivePath), std::move(password), itemIndex, sizeBytes);
        if (! impl)
        {
            return E_OUTOFMEMORY;
        }

        auto cleanup = wil::scope_exit([&] { impl->Release(); });

        const HRESULT initHr = impl->Initialize();
        if (FAILED(initHr))
        {
            return initHr;
        }

        cleanup.release();
        *outReader = impl;
        return S_OK;
    }

    SevenZipItemFileReader(const SevenZipItemFileReader&)            = delete;
    SevenZipItemFileReader(SevenZipItemFileReader&&)                 = delete;
    SevenZipItemFileReader& operator=(const SevenZipItemFileReader&) = delete;
    SevenZipItemFileReader& operator=(SevenZipItemFileReader&&)      = delete;

    ~SevenZipItemFileReader() noexcept
    {
        if (_extractThread.joinable())
        {
            _extractThread.request_stop();
            _extractCv.notify_all();
            _extractThread.join();
        }

        if (_archive)
        {
            static_cast<void>(_archive->Close());
        }
        SecureWipe::SecureClear(_password);
    }

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (ppvObject == nullptr)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileReader))
        {
            *ppvObject = static_cast<IFileReader*>(this);
            AddRef();
            return S_OK;
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (current == 0)
        {
            delete this;
        }
        return current;
    }

    HRESULT STDMETHODCALLTYPE GetSize(uint64_t* sizeBytes) noexcept override
    {
        if (sizeBytes == nullptr)
        {
            return E_POINTER;
        }

        *sizeBytes = _fileSizeBytes;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Seek(__int64 offset, unsigned long origin, uint64_t* newPosition) noexcept override
    {
        if (newPosition == nullptr)
        {
            return E_POINTER;
        }

        *newPosition = 0;

        if (origin != FILE_BEGIN && origin != FILE_CURRENT && origin != FILE_END)
        {
            return E_INVALIDARG;
        }

        __int64 base = 0;
        if (origin == FILE_CURRENT)
        {
            if (_positionBytes > static_cast<uint64_t>((std::numeric_limits<__int64>::max)()))
            {
                return HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW);
            }
            base = static_cast<__int64>(_positionBytes);
        }
        else if (origin == FILE_END)
        {
            if (_fileSizeBytes > static_cast<uint64_t>((std::numeric_limits<__int64>::max)()))
            {
                return HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW);
            }
            base = static_cast<__int64>(_fileSizeBytes);
        }

        const __int64 next = base + offset;
        if (next < 0)
        {
            return HRESULT_FROM_WIN32(ERROR_NEGATIVE_SEEK);
        }

        _positionBytes = static_cast<uint64_t>(next);
        *newPosition   = _positionBytes;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Read(void* buffer, unsigned long bytesToRead, unsigned long* bytesRead) noexcept override
    {
        if (bytesRead == nullptr)
        {
            return E_POINTER;
        }

        *bytesRead = 0;

        if (bytesToRead == 0)
        {
            return S_OK;
        }

        if (buffer == nullptr)
        {
            return E_POINTER;
        }

        const HRESULT terminalStatus = _terminalReadStatus.load(std::memory_order_acquire);
        if (FAILED(terminalStatus))
        {
            return terminalStatus;
        }

        if (_positionBytes >= _fileSizeBytes)
        {
            return S_OK;
        }

        if (_useInMemorySpool)
        {
            const uint64_t remaining = _fileSizeBytes - _positionBytes;
            const unsigned long take = (remaining > static_cast<uint64_t>(bytesToRead)) ? bytesToRead : static_cast<unsigned long>(remaining);

            const uint64_t end    = _positionBytes + static_cast<uint64_t>(take);
            const HRESULT spoolHr = EnsureSpooledUntil(end);
            if (FAILED(spoolHr))
            {
                _terminalReadStatus.store(spoolHr, std::memory_order_release);
                return spoolHr;
            }

            const uint64_t available    = (_spooledBytes > _positionBytes) ? (_spooledBytes - _positionBytes) : 0;
            const unsigned long canTake = (available > static_cast<uint64_t>(take)) ? take : static_cast<unsigned long>(available);
            if (canTake == 0)
            {
                return S_OK;
            }

            if (_positionBytes > static_cast<uint64_t>(std::numeric_limits<size_t>::max()))
            {
                return HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW);
            }

            const size_t offset = static_cast<size_t>(_positionBytes);
            memcpy(buffer, _spool.data() + offset, canTake);

            _positionBytes += static_cast<uint64_t>(canTake);
            *bytesRead = canTake;
            return S_OK;
        }

        if (_itemStream)
        {
            return ReadStreamingItemStream(buffer, bytesToRead, bytesRead);
        }

        return ReadStreamingExtractPipe(buffer, bytesToRead, bytesRead);
    }

private:
    SevenZipItemFileReader(std::wstring archivePath, std::wstring password, uint32_t itemIndex, uint64_t sizeBytes) noexcept
        : _archivePath(std::move(archivePath)),
          _password(std::move(password)),
          _itemIndex(itemIndex),
          _fileSizeBytes(sizeBytes)
    {
    }

    class SpoolOutStream final : public ISequentialOutStream
    {
    public:
        explicit SpoolOutStream(SevenZipItemFileReader* owner) noexcept : _owner(owner)
        {
        }

        SpoolOutStream(const SpoolOutStream&)            = delete;
        SpoolOutStream(SpoolOutStream&&)                 = delete;
        SpoolOutStream& operator=(const SpoolOutStream&) = delete;
        SpoolOutStream& operator=(SpoolOutStream&&)      = delete;

        HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
        {
            if (ppvObject == nullptr)
            {
                return E_POINTER;
            }

            if (riid == IID_IUnknown || riid == IID_ISequentialOutStream)
            {
                *ppvObject = static_cast<ISequentialOutStream*>(this);
                AddRef();
                return S_OK;
            }

            *ppvObject = nullptr;
            return E_NOINTERFACE;
        }

        ULONG STDMETHODCALLTYPE AddRef() noexcept override
        {
            return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
        }

        ULONG STDMETHODCALLTYPE Release() noexcept override
        {
            const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
            if (current == 0)
            {
                delete this;
            }
            return current;
        }

        HRESULT STDMETHODCALLTYPE Write(const void* data, UInt32 size, UInt32* processedSize) noexcept override
        {
            if (processedSize == nullptr)
            {
                return E_POINTER;
            }

            *processedSize = 0;

            if (size == 0)
            {
                return S_OK;
            }

            if (data == nullptr)
            {
                return E_POINTER;
            }

            if (_owner == nullptr)
            {
                return E_POINTER;
            }

            return _owner->WriteExtractBytes(data, size, processedSize);
        }

    private:
        std::atomic_ulong _refCount{1};
        SevenZipItemFileReader* _owner = nullptr; // non-owning
    };

    class ExtractCallback final : public IArchiveExtractCallback, public ICryptoGetTextPassword, public ICryptoGetTextPassword2
    {
    public:
        ExtractCallback(SevenZipItemFileReader* owner, UInt32 itemIndex, const std::wstring* password) noexcept
            : _owner(owner),
              _itemIndex(itemIndex),
              _password(password)
        {
        }

        ExtractCallback(const ExtractCallback&)            = delete;
        ExtractCallback(ExtractCallback&&)                 = delete;
        ExtractCallback& operator=(const ExtractCallback&) = delete;
        ExtractCallback& operator=(ExtractCallback&&)      = delete;

        HRESULT Result() const noexcept
        {
            return OperationResultToHr(_operationResult);
        }

        HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
        {
            if (ppvObject == nullptr)
            {
                return E_POINTER;
            }

            if (riid == IID_IUnknown || riid == IID_IProgress)
            {
                *ppvObject = static_cast<IProgress*>(this);
                AddRef();
                return S_OK;
            }

            if (riid == IID_IArchiveExtractCallback)
            {
                *ppvObject = static_cast<IArchiveExtractCallback*>(this);
                AddRef();
                return S_OK;
            }

            if (riid == IID_ICryptoGetTextPassword)
            {
                *ppvObject = static_cast<ICryptoGetTextPassword*>(this);
                AddRef();
                return S_OK;
            }

            if (riid == IID_ICryptoGetTextPassword2)
            {
                *ppvObject = static_cast<ICryptoGetTextPassword2*>(this);
                AddRef();
                return S_OK;
            }

            *ppvObject = nullptr;
            return E_NOINTERFACE;
        }

        ULONG STDMETHODCALLTYPE AddRef() noexcept override
        {
            return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
        }

        ULONG STDMETHODCALLTYPE Release() noexcept override
        {
            const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
            if (current == 0)
            {
                delete this;
            }
            return current;
        }

        HRESULT STDMETHODCALLTYPE SetTotal(UInt64 total) noexcept override
        {
            if (_owner == nullptr)
            {
                return E_POINTER;
            }

            if (_owner->_extractStopRequested.load(std::memory_order_acquire))
            {
                return E_ABORT;
            }

            _owner->_extractTotalBytes.store(static_cast<uint64_t>(total), std::memory_order_relaxed);
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE SetCompleted(const UInt64* completeValue) noexcept override
        {
            if (_owner == nullptr)
            {
                return E_POINTER;
            }

            if (_owner->_extractStopRequested.load(std::memory_order_acquire))
            {
                return E_ABORT;
            }

            if (completeValue)
            {
                _owner->_extractCompletedBytes.store(static_cast<uint64_t>(*completeValue), std::memory_order_relaxed);
            }
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE GetStream(UInt32 index, ISequentialOutStream** outStream, Int32 askExtractMode) noexcept override
        {
            if (outStream == nullptr)
            {
                return E_POINTER;
            }

            *outStream = nullptr;

            if (askExtractMode != NArchive::NExtract::NAskMode::kExtract)
            {
                return S_OK;
            }

            if (index != _itemIndex)
            {
                return S_OK;
            }

            if (_owner == nullptr)
            {
                return E_POINTER;
            }

            if (_owner->_extractStopRequested.load(std::memory_order_acquire))
            {
                return E_ABORT;
            }

            if (! _stream)
            {
                auto* impl = new (std::nothrow) SpoolOutStream(_owner);
                if (! impl)
                {
                    return E_OUTOFMEMORY;
                }
                _stream.attach(impl);
            }

            *outStream = _stream.get();
            _stream->AddRef();
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE PrepareOperation(Int32 /*askExtractMode*/) noexcept override
        {
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE SetOperationResult(Int32 opRes) noexcept override
        {
            _operationResult = opRes;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE CryptoGetTextPassword(BSTR* password) noexcept override
        {
            if (password == nullptr)
            {
                return E_POINTER;
            }

            *password = nullptr;

            if (_password == nullptr || _password->empty())
            {
                return HRESULT_FROM_WIN32(ERROR_INVALID_PASSWORD);
            }

            const UINT length = static_cast<UINT>(std::min<size_t>(_password->size(), std::numeric_limits<UINT>::max()));
            BSTR allocated    = SysAllocStringLen(_password->data(), length);
            if (! allocated)
            {
                return E_OUTOFMEMORY;
            }

            *password = allocated;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE CryptoGetTextPassword2(Int32* passwordIsDefined, BSTR* password) noexcept override
        {
            if (passwordIsDefined == nullptr || password == nullptr)
            {
                return E_POINTER;
            }

            *password = nullptr;

            if (_password == nullptr || _password->empty())
            {
                *passwordIsDefined = 0;
                return S_OK;
            }

            *passwordIsDefined = 1;

            const UINT length = static_cast<UINT>(std::min<size_t>(_password->size(), std::numeric_limits<UINT>::max()));
            BSTR allocated    = SysAllocStringLen(_password->data(), length);
            if (! allocated)
            {
                return E_OUTOFMEMORY;
            }

            *password = allocated;
            return S_OK;
        }

    private:
        static HRESULT OperationResultToHr(Int32 opRes) noexcept
        {
            switch (opRes)
            {
                case NArchive::NExtract::NOperationResult::kOK: return S_OK;
                case NArchive::NExtract::NOperationResult::kUnsupportedMethod: return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
                case NArchive::NExtract::NOperationResult::kCRCError: return HRESULT_FROM_WIN32(ERROR_CRC);
                case NArchive::NExtract::NOperationResult::kWrongPassword: return HRESULT_FROM_WIN32(ERROR_INVALID_PASSWORD);
                case NArchive::NExtract::NOperationResult::kUnavailable: return HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND);
                case NArchive::NExtract::NOperationResult::kUnexpectedEnd: return HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
                case NArchive::NExtract::NOperationResult::kDataError:
                case NArchive::NExtract::NOperationResult::kDataAfterEnd:
                case NArchive::NExtract::NOperationResult::kIsNotArc:
                case NArchive::NExtract::NOperationResult::kHeadersError: return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                default: return E_FAIL;
            }
        }

        std::atomic_ulong _refCount{1};
        SevenZipItemFileReader* _owner = nullptr; // non-owning
        UInt32 _itemIndex              = 0;
        const std::wstring* _password  = nullptr; // non-owning
        wil::com_ptr<ISequentialOutStream> _stream;
        Int32 _operationResult = NArchive::NExtract::NOperationResult::kOK;
    };

    HRESULT EnsureItemStreamPosition() noexcept
    {
        if (! _itemStream || ! _archiveGetStream)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }

        if (_itemStreamPositionBytes == _positionBytes)
        {
            return S_OK;
        }

        if (_itemStreamPositionBytes > _positionBytes)
        {
            _itemStream.reset();
            const HRESULT streamHr = _archiveGetStream->GetStream(static_cast<UInt32>(_itemIndex), _itemStream.put());
            if (FAILED(streamHr) || ! _itemStream)
            {
                return FAILED(streamHr) ? streamHr : E_NOINTERFACE;
            }
            _itemStreamPositionBytes = 0;
        }

        if (_itemStreamPositionBytes < _positionBytes)
        {
            constexpr size_t kChunkSize = 256u * 1024u;
            if (_scratch.size() < kChunkSize)
            {
                _scratch.resize(kChunkSize);
            }

            uint64_t skipRemaining = _positionBytes - _itemStreamPositionBytes;
            while (skipRemaining != 0)
            {
                const UInt32 request =
                    (skipRemaining > static_cast<uint64_t>(kChunkSize)) ? static_cast<UInt32>(kChunkSize) : static_cast<UInt32>(skipRemaining);

                UInt32 processed = 0;
                const HRESULT hr = _itemStream->Read(_scratch.data(), request, &processed);
                if (FAILED(hr))
                {
                    return hr;
                }

                if (processed == 0)
                {
                    return HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
                }

                _itemStreamPositionBytes += processed;
                skipRemaining -= processed;
            }
        }

        return S_OK;
    }

    HRESULT ReadStreamingItemStream(void* buffer, unsigned long bytesToRead, unsigned long* bytesRead) noexcept
    {
        if (bytesRead == nullptr)
        {
            return E_POINTER;
        }

        *bytesRead = 0;

        const HRESULT alignHr = EnsureItemStreamPosition();
        if (FAILED(alignHr))
        {
            return alignHr;
        }

        const uint64_t remaining = _fileSizeBytes - _positionBytes;
        const unsigned long take = (remaining > static_cast<uint64_t>(bytesToRead)) ? bytesToRead : static_cast<unsigned long>(remaining);

        UInt32 processed = 0;
        HRESULT hr       = _itemStream->Read(buffer, static_cast<UInt32>(take), &processed);
        if (hr == S_FALSE)
        {
            hr = S_OK;
        }

        if (FAILED(hr))
        {
            if (processed == 0)
            {
                _terminalReadStatus.store(hr, std::memory_order_release);
                return hr;
            }

            _terminalReadStatus.store(hr, std::memory_order_release);
            hr = S_OK;
        }

        if (processed == 0 && _positionBytes < _fileSizeBytes)
        {
            const HRESULT eofHr = HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
            _terminalReadStatus.store(eofHr, std::memory_order_release);
            return eofHr;
        }

        _positionBytes += static_cast<uint64_t>(processed);
        _itemStreamPositionBytes += static_cast<uint64_t>(processed);
        *bytesRead = processed;
        return hr;
    }

    void ConsumePipeLocked(size_t bytes, uint8_t* outBuffer) noexcept
    {
        if (bytes == 0 || _pipe.empty())
        {
            return;
        }

        size_t remaining = bytes;
        size_t outOffset = 0;
        while (remaining != 0)
        {
            const size_t contiguous = std::min(remaining, _pipe.size() - _pipeReadIndex);
            if (outBuffer)
            {
                memcpy(outBuffer + outOffset, _pipe.data() + _pipeReadIndex, contiguous);
                outOffset += contiguous;
            }

            _pipeReadIndex = (_pipeReadIndex + contiguous) % _pipe.size();
            _pipeSizeBytes -= contiguous;
            _pipeStartOffsetBytes += static_cast<uint64_t>(contiguous);
            remaining -= contiguous;
        }
    }

    HRESULT RestartExtractStreaming(uint64_t positionBytes) noexcept
    {
        if (_extractThread.joinable())
        {
            _extractThread.request_stop();
            _extractCv.notify_all();
            _extractThread.join();
        }

        if (_archive)
        {
            static_cast<void>(_archive->Close());
        }

        _archive.reset();
        _archiveStream.reset();
        _openCallback.reset();
        _archiveGetStream.reset();
        _itemStream.reset();
        _itemStreamPositionBytes = 0;

        SevenZipLibrary& library = GetSevenZipLibrary();
        const HRESULT loadHr     = library.EnsureLoaded();
        if (FAILED(loadHr))
        {
            return loadHr;
        }

        const SevenZipExports& api = library.Exports();

        wil::com_ptr_nothrow<IInArchive> archive;
        wil::com_ptr_nothrow<IInStream> stream;
        wil::com_ptr_nothrow<IArchiveOpenCallback> openCallback;
        const HRESULT openHr = OpenArchiveAuto(api, _archivePath, _password, archive, stream, openCallback);
        if (FAILED(openHr))
        {
            return openHr;
        }

        {
            std::lock_guard lock(_extractMutex);
            _archive       = std::move(archive);
            _archiveStream = std::move(stream);
            _openCallback  = std::move(openCallback);

            _pipeReadIndex        = 0;
            _pipeWriteIndex       = 0;
            _pipeSizeBytes        = 0;
            _pipeStartOffsetBytes = 0;

            _extractStarted  = false;
            _extractFinished = false;
            _extractStopRequested.store(false, std::memory_order_release);
            _extractWantedBytes = 0;
            _extractTotalBytes.store(0, std::memory_order_relaxed);
            _extractCompletedBytes.store(0, std::memory_order_relaxed);
            _extractStatus = S_OK;

            _positionBytes = positionBytes;
        }

        _extractCv.notify_all();
        return S_OK;
    }

    HRESULT EnsureExtractPipeAlignedLocked(std::unique_lock<std::mutex>& lock) noexcept
    {
        while (_pipeStartOffsetBytes > _positionBytes)
        {
            const uint64_t target = _positionBytes;
            lock.unlock();
            const HRESULT restartHr = RestartExtractStreaming(target);
            lock.lock();
            if (FAILED(restartHr))
            {
                return restartHr;
            }

            if (! _archive)
            {
                return HRESULT_FROM_WIN32(ERROR_INVALID_HANDLE);
            }

            const HRESULT startHr = StartExtractThreadIfNeededLocked();
            if (FAILED(startHr))
            {
                return startHr;
            }

            _extractCv.notify_all();
        }

        while (_pipeStartOffsetBytes < _positionBytes)
        {
            const uint64_t needSkip = _positionBytes - _pipeStartOffsetBytes;

            while (_pipeSizeBytes == 0 && ! _extractFinished && ! _extractStopRequested.load(std::memory_order_acquire))
            {
                _extractCv.wait(lock);
            }

            if (_extractStopRequested.load(std::memory_order_acquire))
            {
                return E_ABORT;
            }

            if (_pipeSizeBytes == 0)
            {
                return FAILED(_extractStatus) ? _extractStatus : HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
            }

            const size_t skipNow = static_cast<size_t>(std::min<uint64_t>(needSkip, static_cast<uint64_t>(_pipeSizeBytes)));
            ConsumePipeLocked(skipNow, nullptr);
            _extractCv.notify_all();
        }

        return S_OK;
    }

    HRESULT ReadStreamingExtractPipe(void* buffer, unsigned long bytesToRead, unsigned long* bytesRead) noexcept
    {
        if (bytesRead == nullptr)
        {
            return E_POINTER;
        }

        *bytesRead = 0;

        if (_pipe.empty())
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }

        std::unique_lock lock(_extractMutex);

        if (! _archive)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_HANDLE);
        }

        const HRESULT startHr = StartExtractThreadIfNeededLocked();
        if (FAILED(startHr))
        {
            return startHr;
        }

        _extractCv.notify_all();

        const HRESULT alignHr = EnsureExtractPipeAlignedLocked(lock);
        if (FAILED(alignHr))
        {
            return alignHr;
        }

        const uint64_t remaining      = _fileSizeBytes - _positionBytes;
        const unsigned long requested = (remaining > static_cast<uint64_t>(bytesToRead)) ? bytesToRead : static_cast<unsigned long>(remaining);

        while (_pipeSizeBytes == 0 && ! _extractFinished && ! _extractStopRequested.load(std::memory_order_acquire))
        {
            _extractCv.wait(lock);
        }

        if (_extractStopRequested.load(std::memory_order_acquire))
        {
            return E_ABORT;
        }

        if (_pipeSizeBytes == 0)
        {
            return FAILED(_extractStatus) ? _extractStatus : HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
        }

        const size_t take = std::min<size_t>(static_cast<size_t>(requested), _pipeSizeBytes);
        ConsumePipeLocked(take, static_cast<uint8_t*>(buffer));

        _positionBytes += static_cast<uint64_t>(take);
        *bytesRead = static_cast<unsigned long>(take);

        lock.unlock();
        _extractCv.notify_all();
        return S_OK;
    }

    HRESULT WriteExtractBytes(const void* data, UInt32 size, UInt32* processedSize) noexcept
    {
        if (processedSize == nullptr)
        {
            return E_POINTER;
        }

        *processedSize = 0;

        if (size == 0)
        {
            return S_OK;
        }

        if (data == nullptr)
        {
            return E_POINTER;
        }

        std::unique_lock lock(_extractMutex);

        if (! _useInMemorySpool)
        {
            if (_pipe.empty())
            {
                return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
            }

            if (_fileSizeBytes != 0)
            {
                const uint64_t producedBytes = _pipeStartOffsetBytes + static_cast<uint64_t>(_pipeSizeBytes);
                if (producedBytes > _fileSizeBytes || static_cast<uint64_t>(size) > (_fileSizeBytes - producedBytes))
                {
                    return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
                }
            }

            const auto* src  = static_cast<const uint8_t*>(data);
            size_t remaining = size;
            size_t offset    = 0;

            while (remaining != 0)
            {
                while (_pipeSizeBytes >= _pipe.size() && ! _extractStopRequested.load(std::memory_order_acquire) && ! _extractFinished)
                {
                    _extractCv.wait(lock);
                }

                if (_extractStopRequested.load(std::memory_order_acquire))
                {
                    return E_ABORT;
                }

                if (_extractFinished)
                {
                    break;
                }

                const size_t freeBytes = _pipe.size() - _pipeSizeBytes;
                const size_t writeNow  = std::min(remaining, freeBytes);
                if (writeNow == 0)
                {
                    continue;
                }

                const size_t first = std::min(writeNow, _pipe.size() - _pipeWriteIndex);
                memcpy(_pipe.data() + _pipeWriteIndex, src + offset, first);
                _pipeWriteIndex = (_pipeWriteIndex + first) % _pipe.size();
                _pipeSizeBytes += first;
                offset += first;
                remaining -= first;

                const size_t second = writeNow - first;
                if (second != 0)
                {
                    memcpy(_pipe.data() + _pipeWriteIndex, src + offset, second);
                    _pipeWriteIndex = (_pipeWriteIndex + second) % _pipe.size();
                    _pipeSizeBytes += second;
                    offset += second;
                    remaining -= second;
                }

                lock.unlock();
                _extractCv.notify_all();
                lock.lock();
            }

            *processedSize = static_cast<UInt32>(offset);
            lock.unlock();
            _extractCv.notify_all();
            return S_OK;
        }

        constexpr uint64_t kExtractPrefetchBytes  = 256u * 1024u;
        constexpr uint64_t kMaxInMemorySpoolBytes = 32u * 1024u * 1024u;
        const uint64_t maxAllowedBytes            = (_fileSizeBytes != 0) ? std::min<uint64_t>(_fileSizeBytes, kMaxInMemorySpoolBytes) : kMaxInMemorySpoolBytes;

        if (_spooledBytes > maxAllowedBytes)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        if (static_cast<uint64_t>(size) > (maxAllowedBytes - _spooledBytes))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        while (! _extractStopRequested.load(std::memory_order_acquire) && ! _extractFinished)
        {
            uint64_t limit = maxAllowedBytes;
            if (_extractWantedBytes <= (std::numeric_limits<uint64_t>::max() - kExtractPrefetchBytes))
            {
                limit = std::min<uint64_t>(maxAllowedBytes, _extractWantedBytes + kExtractPrefetchBytes);
            }

            if (_spooledBytes < limit)
            {
                break;
            }

            _extractCv.wait(lock);
        }

        if (_extractStopRequested.load(std::memory_order_acquire))
        {
            return E_ABORT;
        }

        const size_t currentSize = _spool.size();
        if (currentSize > (std::numeric_limits<size_t>::max() - static_cast<size_t>(size)))
        {
            return E_OUTOFMEMORY;
        }

        const size_t targetSize = currentSize + static_cast<size_t>(size);
        _spool.resize(targetSize);

        memcpy(_spool.data() + currentSize, data, size);
        *processedSize = size;

        _spooledBytes = static_cast<uint64_t>(_spool.size());

        lock.unlock();
        _extractCv.notify_all();
        return S_OK;
    }

    HRESULT StartExtractThreadIfNeededLocked() noexcept
    {
        if (_extractStarted)
        {
            return S_OK;
        }

        if (! _archive)
        {
            return E_FAIL;
        }

        _extractStarted  = true;
        _extractFinished = false;
        _extractStatus   = S_OK;
        _extractStopRequested.store(false, std::memory_order_release);
        _extractTotalBytes.store(0, std::memory_order_relaxed);
        _extractCompletedBytes.store(0, std::memory_order_relaxed);

        // Pin the module so the DLL cannot be unloaded while the extract thread is running.
        _modulePin = AcquireModuleReferenceFromAddress(&kFileSystem7zModuleAnchor);
        if (! _modulePin)
        {
            Debug::Error(L"FileSystem7z: Failed to pin module for SevenZipItemFileReader extract thread");
            return E_FAIL;
        }

        try
        {
            _extractThread = std::jthread([this](std::stop_token stopToken) noexcept { ExtractThreadMain(stopToken); });
        }
        catch (const std::system_error&)
        {
            // Module pin released via RAII if thread creation fails.
            return HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_MEMORY);
        }

        return S_OK;
    }

    void ExtractThreadMain(std::stop_token stopToken) noexcept
    {
        const std::stop_callback stopCallback(stopToken,
                                              [this] noexcept
        {
            _extractStopRequested.store(true, std::memory_order_release);
            _extractCv.notify_all();
        });

        HRESULT status = S_OK;

        auto* callbackImpl = new (std::nothrow) ExtractCallback(this, static_cast<UInt32>(_itemIndex), &_password);
        if (! callbackImpl)
        {
            status = E_OUTOFMEMORY;
        }
        else
        {
            wil::com_ptr<IArchiveExtractCallback> callback;
            callback.attach(callbackImpl);

            const UInt32 index      = static_cast<UInt32>(_itemIndex);
            const HRESULT extractHr = _archive->Extract(&index, 1, 0, callback.get());
            if (FAILED(extractHr))
            {
                status = extractHr;
            }
            else
            {
                status = callbackImpl->Result();
            }
        }

        {
            std::lock_guard lock(_extractMutex);
            _extractStatus   = status;
            _extractFinished = true;
            if (FAILED(status))
            {
                _terminalReadStatus.store(status, std::memory_order_release);
            }
        }

        _extractCv.notify_all();

        if (_archive)
        {
            static_cast<void>(_archive->Close());
        }
    }

    HRESULT EnsureExtractUntil(uint64_t endExclusive) noexcept
    {
        std::unique_lock lock(_extractMutex);

        if (! _archive)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_HANDLE);
        }

        if (endExclusive > _extractWantedBytes)
        {
            _extractWantedBytes = endExclusive;
        }

        const HRESULT startHr = StartExtractThreadIfNeededLocked();
        if (FAILED(startHr))
        {
            return startHr;
        }

        _extractCv.notify_all();

        while (_spooledBytes < endExclusive && ! _extractFinished)
        {
            _extractCv.wait(lock);
        }

        if (_spooledBytes >= endExclusive)
        {
            const bool reachedDeclaredEnd = _fileSizeBytes != 0u && endExclusive >= _fileSizeBytes;
            while (reachedDeclaredEnd && ! _extractFinished)
            {
                _extractCv.wait(lock);
            }

            if (FAILED(_extractStatus))
            {
                _terminalReadStatus.store(_extractStatus, std::memory_order_release);
                return _extractStatus;
            }
            return S_OK;
        }

        if (FAILED(_extractStatus))
        {
            _terminalReadStatus.store(_extractStatus, std::memory_order_release);
            return _extractStatus;
        }

        const HRESULT eofHr = HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
        _terminalReadStatus.store(eofHr, std::memory_order_release);
        return eofHr;
    }

    HRESULT Initialize() noexcept
    {
        SevenZipLibrary& library = GetSevenZipLibrary();
        const HRESULT loadHr     = library.EnsureLoaded();
        if (FAILED(loadHr))
        {
            return loadHr;
        }

        const SevenZipExports& api = library.Exports();

        HRESULT openHr = OpenArchiveAuto(api, _archivePath, _password, _archive, _archiveStream, _openCallback);
        if (FAILED(openHr))
        {
            Debug::Error(L"FileSystem7Z: Failed to open archive: {} (0x{:08X})", _archivePath.c_str(), openHr);
            return openHr;
        }

        _terminalReadStatus.store(S_OK, std::memory_order_release);
        _positionBytes           = 0;
        _itemStreamPositionBytes = 0;

        constexpr uint64_t kMaxInMemorySpoolBytes = 32u * 1024u * 1024u;
        _useInMemorySpool                         = (_fileSizeBytes == 0) || (_fileSizeBytes <= kMaxInMemorySpoolBytes);

        _archiveGetStream.reset();
        _itemStream.reset();

        _spool.clear();
        _spooledBytes = 0;

        constexpr uint64_t kMaxInitialReserveBytes = 4u * 1024u * 1024u;
        if (_useInMemorySpool && _fileSizeBytes != 0 && _fileSizeBytes <= static_cast<uint64_t>(std::numeric_limits<size_t>::max()))
        {
            const uint64_t reserveBytes = std::min<uint64_t>(_fileSizeBytes, kMaxInitialReserveBytes);
            _spool.reserve(static_cast<size_t>(reserveBytes));
        }

#if defined(_DEBUG)
        const bool forceExtractPipeline = g_debugForceSevenZipExtractPipelineForSelfTest.load(std::memory_order_acquire);
#else
        constexpr bool forceExtractPipeline = false;
#endif
        const HRESULT qiHr = forceExtractPipeline ? E_NOINTERFACE : _archive->QueryInterface(IID_IInArchiveGetStream, _archiveGetStream.put_void());
        if (SUCCEEDED(qiHr) && _archiveGetStream)
        {
            const HRESULT streamHr = _archiveGetStream->GetStream(static_cast<UInt32>(_itemIndex), _itemStream.put());
            if (FAILED(streamHr))
            {
                _itemStream.reset();
            }
        }

        _pipeReadIndex        = 0;
        _pipeWriteIndex       = 0;
        _pipeSizeBytes        = 0;
        _pipeStartOffsetBytes = 0;

        if (! _useInMemorySpool && ! _itemStream)
        {
            constexpr size_t kPipeCapacityBytes = 4u * 1024u * 1024u;
            if (_pipe.size() != kPipeCapacityBytes)
            {
                _pipe.clear();
                _pipe.resize(kPipeCapacityBytes);
            }
        }

        return S_OK;
    }

    HRESULT EnsureSpooledUntil(uint64_t endExclusive) noexcept
    {
        if (_fileSizeBytes != 0 && endExclusive > _fileSizeBytes)
        {
            endExclusive = _fileSizeBytes;
        }

        if (! _itemStream)
        {
            return EnsureExtractUntil(endExclusive);
        }

        if (endExclusive <= _spooledBytes)
        {
            return S_OK;
        }

        constexpr size_t kChunkSize = 256u * 1024u;
        if (_scratch.size() < kChunkSize)
        {
            _scratch.resize(kChunkSize);
        }

        while (_spooledBytes < endExclusive)
        {
            const uint64_t remaining = endExclusive - _spooledBytes;
            const UInt32 request     = remaining > static_cast<uint64_t>(kChunkSize) ? static_cast<UInt32>(kChunkSize) : static_cast<UInt32>(remaining);

            UInt32 processed = 0;
            const HRESULT hr = _itemStream->Read(_scratch.data(), request, &processed);
            if (FAILED(hr))
            {
                return hr;
            }

            if (processed == 0)
            {
                return HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
            }

            const size_t currentSize = _spool.size();
            if (currentSize > (std::numeric_limits<size_t>::max() - static_cast<size_t>(processed)))
            {
                return E_OUTOFMEMORY;
            }

            const size_t targetSize = currentSize + static_cast<size_t>(processed);
            _spool.resize(targetSize);

            memcpy(_spool.data() + currentSize, _scratch.data(), processed);
            _spooledBytes += static_cast<uint64_t>(processed);
        }

        return S_OK;
    }

    std::atomic_ulong _refCount{1};

    std::wstring _archivePath;
    std::wstring _password;
    uint32_t _itemIndex     = 0;
    uint64_t _fileSizeBytes = 0;

    wil::com_ptr_nothrow<IInArchive> _archive;
    wil::com_ptr_nothrow<IInStream> _archiveStream;
    wil::com_ptr_nothrow<IArchiveOpenCallback> _openCallback;
    wil::com_ptr<IInArchiveGetStream> _archiveGetStream;
    wil::com_ptr<ISequentialInStream> _itemStream;

    uint64_t _itemStreamPositionBytes = 0;

    bool _useInMemorySpool = true;
    std::atomic<HRESULT> _terminalReadStatus{S_OK};

    std::vector<uint8_t> _spool;
    uint64_t _spooledBytes = 0;

    std::vector<uint8_t> _pipe;
    size_t _pipeReadIndex          = 0;
    size_t _pipeWriteIndex         = 0;
    size_t _pipeSizeBytes          = 0;
    uint64_t _pipeStartOffsetBytes = 0;

    uint64_t _positionBytes = 0;
    std::vector<uint8_t> _scratch;

    std::mutex _extractMutex;
    std::condition_variable _extractCv;
    wil::unique_hmodule _modulePin;
    std::jthread _extractThread;
    uint64_t _extractWantedBytes = 0;
    std::atomic<uint64_t> _extractTotalBytes{0};
    std::atomic<uint64_t> _extractCompletedBytes{0};
    HRESULT _extractStatus = S_OK;
    bool _extractStarted   = false;
    bool _extractFinished  = false;
    std::atomic<bool> _extractStopRequested{false};
};

HRESULT
CreateSevenZipItemFileReader(std::wstring archivePath, std::wstring password, uint32_t itemIndex, uint64_t sizeBytes, IFileReader** outReader) noexcept
{
    return SevenZipItemFileReader::Create(std::move(archivePath), std::move(password), itemIndex, sizeBytes, outReader);
}

std::wstring ArchiveStringProperty(IInArchive* archive, UInt32 index, PROPID propId) noexcept
{
    if (! archive)
    {
        return {};
    }

    PROPVARIANT var{};
    PropVariantInit(&var);
    var.vt = VT_EMPTY;

    const HRESULT hr = archive->GetProperty(index, propId, &var);
    if (FAILED(hr))
    {
        return {};
    }

    auto clear = wil::scope_exit([&] { PropVariantClear(&var); });
    return PropVariantToWideString(var);
}

bool ArchiveBoolProperty(IInArchive* archive, UInt32 index, PROPID propId, bool& outValue) noexcept
{
    outValue = false;

    if (! archive)
    {
        return false;
    }

    PROPVARIANT var{};
    PropVariantInit(&var);
    var.vt = VT_EMPTY;

    const HRESULT hr = archive->GetProperty(index, propId, &var);
    if (FAILED(hr))
    {
        return false;
    }

    auto clear = wil::scope_exit([&] { PropVariantClear(&var); });

    if (var.vt == VT_BOOL)
    {
        outValue = (var.boolVal != VARIANT_FALSE);
        return true;
    }

    if (var.vt == VT_UI4)
    {
        outValue = (var.ulVal != 0);
        return true;
    }

    if (var.vt == VT_I4)
    {
        outValue = (var.lVal != 0);
        return true;
    }

    return false;
}

bool ArchiveUInt64Property(IInArchive* archive, UInt32 index, PROPID propId, uint64_t& outValue) noexcept
{
    outValue = 0;

    if (! archive)
    {
        return false;
    }

    PROPVARIANT var{};
    PropVariantInit(&var);
    var.vt = VT_EMPTY;

    const HRESULT hr = archive->GetProperty(index, propId, &var);
    if (FAILED(hr))
    {
        return false;
    }

    auto clear = wil::scope_exit([&] { PropVariantClear(&var); });

    if (var.vt == VT_UI8)
    {
        outValue = static_cast<uint64_t>(var.uhVal.QuadPart);
        return true;
    }

    if (var.vt == VT_UI4)
    {
        outValue = static_cast<uint64_t>(var.ulVal);
        return true;
    }

    if (var.vt == VT_I8 && var.hVal.QuadPart >= 0)
    {
        outValue = static_cast<uint64_t>(var.hVal.QuadPart);
        return true;
    }

    if (var.vt == VT_I4 && var.lVal >= 0)
    {
        outValue = static_cast<uint64_t>(var.lVal);
        return true;
    }

    return false;
}

bool ArchiveFileTimePropertyUtc(IInArchive* archive, UInt32 index, PROPID propId, int64_t& outFileTimeUtc) noexcept
{
    outFileTimeUtc = 0;

    if (! archive)
    {
        return false;
    }

    PROPVARIANT var{};
    PropVariantInit(&var);
    var.vt = VT_EMPTY;

    const HRESULT hr = archive->GetProperty(index, propId, &var);
    if (FAILED(hr))
    {
        return false;
    }

    auto clear = wil::scope_exit([&] { PropVariantClear(&var); });

    if (var.vt != VT_FILETIME)
    {
        return false;
    }

    ULARGE_INTEGER uli{};
    uli.LowPart    = var.filetime.dwLowDateTime;
    uli.HighPart   = var.filetime.dwHighDateTime;
    outFileTimeUtc = static_cast<int64_t>(uli.QuadPart);
    return true;
}

#if defined(_DEBUG)
[[nodiscard]] uint32_t DebugZipCrc32(std::span<const uint8_t> bytes) noexcept
{
    uint32_t crc = 0xffffffffu;
    for (const uint8_t byte : bytes)
    {
        crc ^= byte;
        for (unsigned int bit = 0; bit < 8u; ++bit)
        {
            const uint32_t mask = 0u - (crc & 1u);
            crc                 = (crc >> 1u) ^ (0xedb88320u & mask);
        }
    }
    return ~crc;
}

void DebugAppendZip16(std::vector<uint8_t>& bytes, uint16_t value)
{
    bytes.push_back(static_cast<uint8_t>(value & 0xffu));
    bytes.push_back(static_cast<uint8_t>((value >> 8u) & 0xffu));
}

void DebugAppendZip32(std::vector<uint8_t>& bytes, uint32_t value)
{
    DebugAppendZip16(bytes, static_cast<uint16_t>(value & 0xffffu));
    DebugAppendZip16(bytes, static_cast<uint16_t>((value >> 16u) & 0xffffu));
}

[[nodiscard]] std::vector<uint8_t> BuildDebugCorruptZip()
{
    constexpr std::string_view kName = "payload.bin";
    constexpr size_t kPayloadBytes   = 32u * 1024u;

    std::vector<uint8_t> payload(kPayloadBytes);
    for (size_t index = 0; index < payload.size(); ++index)
    {
        payload[index] = static_cast<uint8_t>(index & 0xffu);
    }

    const uint32_t expectedCrc = DebugZipCrc32(payload);

    // A single raw-DEFLATE stored block. Mutating its data after calculating the CRC keeps the
    // archive structurally valid while guaranteeing a terminal CRC failure during extraction.
    std::vector<uint8_t> compressed;
    compressed.reserve(payload.size() + 5u);
    compressed.push_back(0x01u);
    DebugAppendZip16(compressed, static_cast<uint16_t>(payload.size()));
    DebugAppendZip16(compressed, static_cast<uint16_t>(~static_cast<uint16_t>(payload.size())));
    compressed.insert(compressed.end(), payload.begin(), payload.end());
    compressed[5] ^= 0x01u;

    std::vector<uint8_t> archive;
    archive.reserve(compressed.size() + 128u);

    DebugAppendZip32(archive, 0x04034b50u);
    DebugAppendZip16(archive, 20u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 8u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip32(archive, expectedCrc);
    DebugAppendZip32(archive, static_cast<uint32_t>(compressed.size()));
    DebugAppendZip32(archive, static_cast<uint32_t>(payload.size()));
    DebugAppendZip16(archive, static_cast<uint16_t>(kName.size()));
    DebugAppendZip16(archive, 0u);
    archive.insert(archive.end(), kName.begin(), kName.end());
    archive.insert(archive.end(), compressed.begin(), compressed.end());

    const uint32_t centralOffset = static_cast<uint32_t>(archive.size());
    DebugAppendZip32(archive, 0x02014b50u);
    DebugAppendZip16(archive, 20u);
    DebugAppendZip16(archive, 20u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 8u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip32(archive, expectedCrc);
    DebugAppendZip32(archive, static_cast<uint32_t>(compressed.size()));
    DebugAppendZip32(archive, static_cast<uint32_t>(payload.size()));
    DebugAppendZip16(archive, static_cast<uint16_t>(kName.size()));
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip32(archive, 0u);
    DebugAppendZip32(archive, 0u);
    archive.insert(archive.end(), kName.begin(), kName.end());

    const uint32_t centralSize = static_cast<uint32_t>(archive.size()) - centralOffset;
    DebugAppendZip32(archive, 0x06054b50u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 1u);
    DebugAppendZip16(archive, 1u);
    DebugAppendZip32(archive, centralSize);
    DebugAppendZip32(archive, centralOffset);
    DebugAppendZip16(archive, 0u);
    return archive;
}

struct DebugStoredZipEntry final
{
    std::string_view name;
    std::string_view contents;
};

[[nodiscard]] std::vector<uint8_t> BuildDebugStoredZip(std::span<const DebugStoredZipEntry> entries)
{
    struct CentralRecord final
    {
        DebugStoredZipEntry entry;
        uint32_t crc         = 0;
        uint32_t localOffset = 0;
    };

    std::vector<uint8_t> archive;
    std::vector<CentralRecord> centralRecords;
    centralRecords.reserve(entries.size());
    for (const DebugStoredZipEntry& entry : entries)
    {
        const auto bytes = std::span(reinterpret_cast<const uint8_t*>(entry.contents.data()), entry.contents.size());
        CentralRecord record{.entry = entry, .crc = DebugZipCrc32(bytes), .localOffset = static_cast<uint32_t>(archive.size())};

        DebugAppendZip32(archive, 0x04034b50u);
        DebugAppendZip16(archive, 20u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip32(archive, record.crc);
        DebugAppendZip32(archive, static_cast<uint32_t>(entry.contents.size()));
        DebugAppendZip32(archive, static_cast<uint32_t>(entry.contents.size()));
        DebugAppendZip16(archive, static_cast<uint16_t>(entry.name.size()));
        DebugAppendZip16(archive, 0u);
        archive.insert(archive.end(), entry.name.begin(), entry.name.end());
        archive.insert(archive.end(), entry.contents.begin(), entry.contents.end());
        centralRecords.push_back(record);
    }

    const uint32_t centralOffset = static_cast<uint32_t>(archive.size());
    for (const CentralRecord& record : centralRecords)
    {
        DebugAppendZip32(archive, 0x02014b50u);
        DebugAppendZip16(archive, 20u);
        DebugAppendZip16(archive, 20u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip32(archive, record.crc);
        DebugAppendZip32(archive, static_cast<uint32_t>(record.entry.contents.size()));
        DebugAppendZip32(archive, static_cast<uint32_t>(record.entry.contents.size()));
        DebugAppendZip16(archive, static_cast<uint16_t>(record.entry.name.size()));
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip16(archive, 0u);
        DebugAppendZip32(archive, 0u);
        DebugAppendZip32(archive, record.localOffset);
        archive.insert(archive.end(), record.entry.name.begin(), record.entry.name.end());
    }

    const uint32_t centralSize = static_cast<uint32_t>(archive.size()) - centralOffset;
    DebugAppendZip32(archive, 0x06054b50u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, 0u);
    DebugAppendZip16(archive, static_cast<uint16_t>(centralRecords.size()));
    DebugAppendZip16(archive, static_cast<uint16_t>(centralRecords.size()));
    DebugAppendZip32(archive, centralSize);
    DebugAppendZip32(archive, centralOffset);
    DebugAppendZip16(archive, 0u);
    return archive;
}

[[nodiscard]] HRESULT RunDebugArchiveIndexCollisionSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    const auto check = [&](bool condition, const wchar_t* message) noexcept
    {
        if (condition)
        {
            ++passed;
        }
        else
        {
            ++failed;
            Debug::Error(L"FileSystem7z collision-index selftest failed: {}", message);
        }
    };

    wchar_t tempDirectory[MAX_PATH]{};
    wchar_t tempPath[MAX_PATH]{};
    check(GetTempPathW(static_cast<DWORD>(std::size(tempDirectory)), tempDirectory) != 0, L"temporary directory should resolve");
    check(GetTempFileNameW(tempDirectory, L"RS7", 0u, tempPath) != 0, L"temporary archive path should resolve");
    if (tempPath[0] == L'\0')
    {
        return E_FAIL;
    }

    std::wstring archivePath(tempPath);
    static_cast<void>(DeleteFileW(tempPath));
    archivePath.append(L".zip");
    const auto deleteTemp = wil::scope_exit([&] { static_cast<void>(DeleteFileW(archivePath.c_str())); });

    constexpr std::array entries{
        DebugStoredZipEntry{"foo", "file-wins"},
        DebugStoredZipEntry{"foo/bar.txt", "blocked-child"},
        DebugStoredZipEntry{"dup.txt", "first"},
        DebugStoredZipEntry{"dup.txt", "second"},
        DebugStoredZipEntry{"root.txt", "root"},
    };
    const std::vector<uint8_t> archive = BuildDebugStoredZip(entries);
    wil::unique_hfile file(CreateFileW(archivePath.c_str(), GENERIC_WRITE, 0u, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_TEMPORARY, nullptr));
    if (! file)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }
    DWORD written = 0;
    check(WriteFile(file.get(), archive.data(), static_cast<DWORD>(archive.size()), &written, nullptr) != 0 && written == archive.size(),
          L"collision archive fixture should be written completely");
    file.reset();

    wil::com_ptr_nothrow<IFileSystem> fileSystem;
    fileSystem.attach(static_cast<IFileSystem*>(new (std::nothrow) FileSystem7z()));
    if (! fileSystem)
    {
        return E_OUTOFMEMORY;
    }
    wil::com_ptr_nothrow<IFileSystemInitialize> initialize;
    if (! fileSystem.try_query_to(initialize.put()) || ! initialize)
    {
        return E_NOINTERFACE;
    }
    const HRESULT initializeHr = initialize->Initialize(archivePath.c_str(), nullptr);
    check(SUCCEEDED(initializeHr), L"file/ancestor and duplicate collisions should not reject the archive index");
    if (FAILED(initializeHr))
    {
        return initializeHr;
    }

    wil::com_ptr_nothrow<IFilesInformation> rootInfo;
    const HRESULT rootHr = fileSystem->ReadDirectoryInfo(L"/", rootInfo.put());
    check(SUCCEEDED(rootHr) && rootInfo, L"collision archive root should remain browsable");
    if (! rootInfo)
    {
        return FAILED(rootHr) ? rootHr : E_FAIL;
    }

    bool foundFoo  = false;
    bool foundDup  = false;
    bool foundRoot = false;
    for (unsigned int index = 0u;; ++index)
    {
        FileInfo* entry     = nullptr;
        const HRESULT getHr = rootInfo->Get(index, &entry);
        if (getHr == HRESULT_FROM_WIN32(ERROR_NO_MORE_FILES))
        {
            break;
        }
        if (FAILED(getHr) || ! entry)
        {
            return FAILED(getHr) ? getHr : E_FAIL;
        }
        const std::wstring_view name(entry->FileName, static_cast<size_t>(entry->FileNameSize) / sizeof(wchar_t));
        foundFoo |= name == L"foo";
        foundDup |= name == L"dup.txt";
        foundRoot |= name == L"root.txt";
    }
    check(foundFoo && foundDup && foundRoot, L"collision archive root should retain first entries and unaffected siblings");

    wil::com_ptr_nothrow<IFileSystemIO> fileIo;
    if (! fileSystem.try_query_to(fileIo.put()) || ! fileIo)
    {
        return E_NOINTERFACE;
    }
    wil::com_ptr_nothrow<IFileReader> blockedReader;
    const HRESULT blockedHr = fileIo->CreateFileReader(L"/foo/bar.txt", blockedReader.put());
    check(blockedHr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || blockedHr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND),
          L"an entry below a first-indexed file must be dropped instead of exposed through an invalid hierarchy");
    return failed == 0u ? S_OK : E_FAIL;
}

[[nodiscard]] HRESULT RunDebugCorruptArchiveReaderSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    const auto check = [&](bool condition, const wchar_t* message) noexcept
    {
        if (condition)
        {
            ++passed;
            return;
        }

        ++failed;
        Debug::Error(L"FileSystem7z corrupt-reader selftest failed: {}", message);
    };

    wchar_t tempDirectory[MAX_PATH]{};
    wchar_t tempPath[MAX_PATH]{};
    check(GetTempPathW(static_cast<DWORD>(std::size(tempDirectory)), tempDirectory) != 0, L"temporary directory should resolve");
    check(GetTempFileNameW(tempDirectory, L"RS7", 0u, tempPath) != 0, L"temporary archive path should resolve");
    if (tempPath[0] == L'\0')
    {
        return E_FAIL;
    }

    std::wstring archivePath(tempPath);
    static_cast<void>(DeleteFileW(tempPath));
    archivePath.append(L".zip");

    const auto deleteTemp = wil::scope_exit([&] { static_cast<void>(DeleteFileW(archivePath.c_str())); });
    wil::unique_hfile file(CreateFileW(archivePath.c_str(), GENERIC_WRITE, 0u, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_TEMPORARY, nullptr));
    check(static_cast<bool>(file), L"temporary archive should open for writing");
    if (! file)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }

    const std::vector<uint8_t> archive = BuildDebugCorruptZip();
    DWORD written                      = 0;
    check(WriteFile(file.get(), archive.data(), static_cast<DWORD>(archive.size()), &written, nullptr) != 0 && written == archive.size(),
          L"corrupt archive fixture should be written completely");
    file.reset();

    wil::com_ptr_nothrow<IFileSystem> fileSystem;
    fileSystem.attach(static_cast<IFileSystem*>(new (std::nothrow) FileSystem7z()));
    check(static_cast<bool>(fileSystem), L"filesystem allocation should succeed");
    if (! fileSystem)
    {
        return E_OUTOFMEMORY;
    }

    wil::com_ptr_nothrow<IFileSystemInitialize> initialize;
    check(fileSystem.try_query_to(initialize.put()) && initialize, L"filesystem should expose initialization");
    if (! initialize)
    {
        return E_NOINTERFACE;
    }

    check(SUCCEEDED(initialize->Initialize(archivePath.c_str(), nullptr)), L"corrupt payload archive should remain structurally openable");

    wil::com_ptr_nothrow<IFileSystemIO> fileIo;
    check(fileSystem.try_query_to(fileIo.put()) && fileIo, L"filesystem should expose file readers");
    if (! fileIo)
    {
        return E_NOINTERFACE;
    }

    wil::com_ptr_nothrow<IFileReader> reader;
    g_debugForceSevenZipExtractPipelineForSelfTest.store(true, std::memory_order_release);
    const auto restoreReaderPipeline = wil::scope_exit([&] { g_debugForceSevenZipExtractPipelineForSelfTest.store(false, std::memory_order_release); });
    const HRESULT readerHr           = fileIo->CreateFileReader(L"/payload.bin", reader.put());
    check(SUCCEEDED(readerHr) && reader, L"corrupt payload entry should create a reader");
    if (! reader)
    {
        return FAILED(readerHr) ? readerHr : E_FAIL;
    }

    std::array<std::byte, 4096> output{};
    HRESULT terminalHr      = S_OK;
    unsigned long bytesRead = 0;
    for (unsigned int attempt = 0; attempt < 16u; ++attempt)
    {
        bytesRead        = 0;
        const HRESULT hr = reader->Read(output.data(), static_cast<unsigned long>(output.size()), &bytesRead);
        if (FAILED(hr))
        {
            terminalHr = hr;
            break;
        }
        if (bytesRead == 0u)
        {
            break;
        }
    }
    check(FAILED(terminalHr), L"corrupt payload should produce a terminal read failure");

    bytesRead              = 999u;
    const HRESULT repeatHr = reader->Read(output.data(), 1u, &bytesRead);
    check(repeatHr == terminalHr && bytesRead == 0u, L"terminal read failure should repeat without becoming EOF success");

    uint64_t position = 999u;
    check(SUCCEEDED(reader->Seek(0, FILE_BEGIN, &position)) && position == 0u, L"seek should update position after terminal failure");

    bytesRead                = 999u;
    const HRESULT seekReadHr = reader->Read(output.data(), 1u, &bytesRead);
    check(seekReadHr == terminalHr && bytesRead == 0u, L"seek should not clear the terminal read failure");
    return failed == 0u ? S_OK : E_FAIL;
}

[[nodiscard]] HRESULT RunDebugArchiveIndexCancellationSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    const auto check = [&](bool condition, const wchar_t* message) noexcept
    {
        if (condition)
        {
            ++passed;
        }
        else
        {
            ++failed;
            Debug::Error(L"FileSystem7z cancellable-index selftest failed: {}", message);
        }
    };

    wchar_t tempDirectory[MAX_PATH]{};
    wchar_t tempPath[MAX_PATH]{};
    if (GetTempPathW(static_cast<DWORD>(std::size(tempDirectory)), tempDirectory) == 0 || GetTempFileNameW(tempDirectory, L"RS7", 0u, tempPath) == 0)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }

    std::wstring archivePath(tempPath);
    static_cast<void>(DeleteFileW(tempPath));
    archivePath.append(L".zip");
    const auto deleteTemp = wil::scope_exit([&] { static_cast<void>(DeleteFileW(archivePath.c_str())); });

    constexpr std::array entries{DebugStoredZipEntry{"one.txt", "one"}, DebugStoredZipEntry{"two.txt", "two"}};
    const std::vector<uint8_t> archive = BuildDebugStoredZip(entries);
    wil::unique_hfile file(CreateFileW(archivePath.c_str(), GENERIC_WRITE, 0u, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_TEMPORARY, nullptr));
    if (! file)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }
    DWORD written = 0u;
    if (WriteFile(file.get(), archive.data(), static_cast<DWORD>(archive.size()), &written, nullptr) == 0 || written != archive.size())
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }
    file.reset();

    wil::com_ptr_nothrow<IFileSystem> fileSystem;
    fileSystem.attach(static_cast<IFileSystem*>(new (std::nothrow) FileSystem7z()));
    if (! fileSystem)
    {
        return E_OUTOFMEMORY;
    }

    wil::com_ptr_nothrow<IInformations> information;
    wil::com_ptr_nothrow<IFileSystemInitialize> initialize;
    wil::com_ptr_nothrow<IFileSystemCancellableDirectoryEnumeration> cancellable;
    if (! fileSystem.try_query_to(information.put()) || ! information || ! fileSystem.try_query_to(initialize.put()) || ! initialize ||
        ! fileSystem.try_query_to(cancellable.put()) || ! cancellable)
    {
        return E_NOINTERFACE;
    }

    check(information->SetConfiguration(R"json({"debugIndexBuildDelayMs":1000})json") == S_OK, L"debug delay configuration should be accepted");
    check(initialize->Initialize(archivePath.c_str(), nullptr) == S_OK, L"cancellation fixture should initialize");

    class CancelAtFirstCheckpoint final : public IFileSystemDirectoryEnumerationCallback
    {
    public:
        HRESULT STDMETHODCALLTYPE DirectoryEnumerationProgress(uint64_t, uint64_t, void*) noexcept override
        {
            ++progressCalls;
            return S_OK;
        }

        HRESULT STDMETHODCALLTYPE DirectoryEnumerationShouldCancel(BOOL* cancel, void*) noexcept override
        {
            if (! cancel)
            {
                return E_POINTER;
            }
            *cancel = progressCalls > 0u ? TRUE : FALSE;
            return S_OK;
        }

        unsigned int progressCalls = 0u;
    } callback;

    const uint64_t startTick = GetTickCount64();
    wil::com_ptr_nothrow<IFilesInformation> cancelledResult;
    const HRESULT cancelledHr = cancellable->ReadDirectoryInfoCancellable(L"/", &callback, nullptr, cancelledResult.put());
    const uint64_t elapsedMs  = GetTickCount64() - startTick;
    check(cancelledHr == HRESULT_FROM_WIN32(ERROR_CANCELLED) && ! cancelledResult,
          L"cancellable enumeration should return cancellation without publishing a partial index");
    check(callback.progressCalls > 0u && elapsedMs < 500u, L"cancellation should interrupt the simulated blocked index promptly");

    check(information->SetConfiguration("{}") == S_OK, L"debug delay should reset after cancellation");
    wil::com_ptr_nothrow<IFilesInformation> retryResult;
    const HRESULT retryHr = fileSystem->ReadDirectoryInfo(L"/", retryResult.put());
    check(retryHr == S_OK && retryResult, L"a cancelled index build must remain retryable and complete on the next request");
    return failed == 0u ? S_OK : E_FAIL;
}
#endif
} // namespace

#if defined(_DEBUG)
extern "C" __declspec(dllexport) HRESULT __stdcall RedSalamander7zDebugSelfTests(unsigned int* passed, unsigned int* failed)
{
    if (passed == nullptr || failed == nullptr)
    {
        return E_POINTER;
    }

    *passed                      = 0u;
    *failed                      = 0u;
    const HRESULT collisionHr    = RunDebugArchiveIndexCollisionSelfTest(*passed, *failed);
    const HRESULT corruptHr      = RunDebugCorruptArchiveReaderSelfTest(*passed, *failed);
    const HRESULT cancellationHr = RunDebugArchiveIndexCancellationSelfTest(*passed, *failed);
    const HRESULT hr             = FAILED(collisionHr) ? collisionHr : (FAILED(corruptHr) ? corruptHr : cancellationHr);
    return *failed == 0u ? S_OK : (FAILED(hr) ? hr : E_FAIL);
}
#endif

HRESULT FileSystem7z::BuildIndex(const std::wstring& archivePath,
                                 const std::wstring& password,
                                 uint64_t expectedGeneration,
                                 IFileSystemDirectoryEnumerationCallback* callback,
                                 void* cookie,
                                 std::unordered_map<std::wstring, ArchiveEntry>& outEntries,
                                 std::unordered_map<std::wstring, std::vector<std::wstring>>& outChildren) noexcept
{
    outEntries.clear();
    outChildren.clear();

    const auto checkProgress = [&](uint64_t scannedEntries, uint64_t totalEntries) noexcept -> HRESULT
    {
        _indexScannedEntries.store(scannedEntries, std::memory_order_release);
        if (_indexGeneration.load(std::memory_order_acquire) != expectedGeneration)
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }
        return ReportArchiveIndexProgress(callback, cookie, scannedEntries, totalEntries);
    };

    HRESULT progressHr = checkProgress(0u, 0u);
    if (FAILED(progressHr))
    {
        return progressHr;
    }

    const DWORD attrs = GetFileAttributesW(archivePath.c_str());
    if (attrs == INVALID_FILE_ATTRIBUTES)
    {
        const DWORD lastError = GetLastError();
        return HRESULT_FROM_WIN32(lastError != 0 ? lastError : ERROR_FILE_NOT_FOUND);
    }

    if ((attrs & FILE_ATTRIBUTE_DIRECTORY) != 0)
    {
        return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
    }

    SevenZipLibrary& library = GetSevenZipLibrary();
    const HRESULT loadHr     = library.EnsureLoaded();
    if (FAILED(loadHr))
    {
        return loadHr;
    }

    const SevenZipExports& api = library.Exports();

    wil::com_ptr_nothrow<IInArchive> archive;
    wil::com_ptr_nothrow<IInStream> stream;
    wil::com_ptr_nothrow<IArchiveOpenCallback> openCallback;

    const HRESULT openHr = OpenArchiveAuto(api, archivePath, password, archive, stream, openCallback, callback, cookie, &_indexGeneration, expectedGeneration);
    if (FAILED(openHr))
    {
        return openHr;
    }

    auto closeArchive = wil::scope_exit([&] { static_cast<void>(archive->Close()); });

    UInt32 numItems = 0;
    HRESULT hr      = archive->GetNumberOfItems(&numItems);
    if (FAILED(hr))
    {
        return hr;
    }

    constexpr UInt32 kMaxIndexItems = 1'000'000u;
    if (numItems > kMaxIndexItems)
    {
        return HRESULT_FROM_WIN32(ERROR_FILE_TOO_LARGE);
    }

    constexpr size_t kMaxIndexTextBytes = 128u * 1024u * 1024u;
    size_t rawTextBytes                 = 0u;

    struct Raw
    {
        std::wstring key;
        bool isDirectory      = false;
        uint64_t sizeBytes    = 0;
        int64_t lastWriteTime = 0;
        std::optional<uint32_t> itemIndex;
    };

    std::vector<Raw> raws;
    raws.reserve(static_cast<size_t>(numItems));

    for (UInt32 i = 0; i < numItems; ++i)
    {
        if ((i % 64u) == 0u)
        {
            progressHr = checkProgress(i, numItems);
            if (FAILED(progressHr))
            {
                return progressHr;
            }
        }

        std::wstring pathText = ArchiveStringProperty(archive.get(), i, kpidPath);
        if (pathText.empty())
        {
            pathText = ArchiveStringProperty(archive.get(), i, kpidName);
        }

        if (pathText.empty())
        {
            continue;
        }

        Raw raw{};
        raw.key = NormalizeArchiveEntryKey(pathText);
        if (raw.key.empty())
        {
            continue;
        }
        const size_t keyBytes = raw.key.size() * sizeof(wchar_t);
        if (keyBytes > kMaxIndexTextBytes - (std::min)(rawTextBytes, kMaxIndexTextBytes))
        {
            return HRESULT_FROM_WIN32(ERROR_FILE_TOO_LARGE);
        }
        rawTextBytes += keyBytes;
        raw.itemIndex = static_cast<uint32_t>(i);

        bool isDir        = false;
        const bool hasDir = ArchiveBoolProperty(archive.get(), i, kpidIsDir, isDir);
        if (! hasDir)
        {
            if (! pathText.empty() && (pathText.back() == L'/' || pathText.back() == L'\\'))
            {
                isDir = true;
            }
        }
        raw.isDirectory = isDir;

        if (! isDir)
        {
            static_cast<void>(ArchiveUInt64Property(archive.get(), i, kpidSize, raw.sizeBytes));
        }

        static_cast<void>(ArchiveFileTimePropertyUtc(archive.get(), i, kpidMTime, raw.lastWriteTime));

        raws.emplace_back(std::move(raw));
    }

    progressHr = checkProgress(numItems, static_cast<uint64_t>(numItems) + raws.size());
    if (FAILED(progressHr))
    {
        return progressHr;
    }

    outEntries.emplace(std::wstring(), ArchiveEntry{true, 0, 0, std::nullopt});

    size_t indexedTextBytes       = 0u;
    const auto reserveIndexedText = [&](std::wstring_view first, std::wstring_view second = {}) noexcept -> bool
    {
        const size_t firstBytes  = first.size() * sizeof(wchar_t);
        const size_t secondBytes = second.size() * sizeof(wchar_t);
        if (firstBytes > kMaxIndexTextBytes - (std::min)(indexedTextBytes, kMaxIndexTextBytes))
        {
            return false;
        }
        indexedTextBytes += firstBytes;
        if (secondBytes > kMaxIndexTextBytes - (std::min)(indexedTextBytes, kMaxIndexTextBytes))
        {
            return false;
        }
        indexedTextBytes += secondBytes;
        return true;
    };

    const auto ensureDir = [&](const std::wstring& key) noexcept -> HRESULT
    {
        if (key.empty())
        {
            return S_OK;
        }

        const auto existing = outEntries.find(key);
        if (existing != outEntries.end())
        {
            if (! existing->second.isDirectory)
            {
                Debug::Warning(L"FileSystem7z: ignoring archive hierarchy below file entry '{}'.", key);
                return S_FALSE;
            }
            return S_OK;
        }

        const std::wstring parent = ParentKey(key);
        if (outEntries.size() >= kMaxIndexItems || ! reserveIndexedText(key, parent))
        {
            return HRESULT_FROM_WIN32(ERROR_FILE_TOO_LARGE);
        }
        outEntries.emplace(key, ArchiveEntry{true, 0, 0, std::nullopt});
        outChildren[parent].push_back(key);
        return S_OK;
    };

    size_t rawIndex = 0u;
    for (const auto& raw : raws)
    {
        if ((rawIndex % 64u) == 0u)
        {
            progressHr = checkProgress(static_cast<uint64_t>(numItems) + rawIndex, static_cast<uint64_t>(numItems) + raws.size());
            if (FAILED(progressHr))
            {
                return progressHr;
            }
        }
        ++rawIndex;

        if (raw.key.empty())
        {
            continue;
        }

        std::wstring parent        = ParentKey(raw.key);
        bool blockedByFileAncestor = false;
        if (! parent.empty())
        {
            size_t start = 0;
            while (start < raw.key.size())
            {
                const size_t slash = raw.key.find(L'/', start);
                if (slash == std::wstring::npos)
                {
                    break;
                }

                const std::wstring dirKey = raw.key.substr(0, slash);
                hr                        = ensureDir(dirKey);
                if (FAILED(hr))
                {
                    return hr;
                }
                if (hr == S_FALSE)
                {
                    blockedByFileAncestor = true;
                    break;
                }
                start = slash + 1;
            }
        }

        if (blockedByFileAncestor)
        {
            Debug::Warning(L"FileSystem7z: skipped conflicting archive entry '{}' because an ancestor is a file.", raw.key);
            continue;
        }

        if (raw.isDirectory)
        {
            hr = ensureDir(raw.key);
            if (FAILED(hr))
            {
                return hr;
            }

            auto dirIt = outEntries.find(raw.key);
            if (hr == S_OK && dirIt != outEntries.end() && dirIt->second.isDirectory)
            {
                if (dirIt->second.itemIndex.has_value())
                {
                    Debug::Warning(L"FileSystem7z: skipped duplicate directory entry '{}'; the first indexed entry wins.", raw.key);
                }
                else
                {
                    dirIt->second.lastWriteTime = raw.lastWriteTime;
                    dirIt->second.itemIndex     = raw.itemIndex;
                }
            }
            else if (hr == S_FALSE)
            {
                Debug::Warning(L"FileSystem7z: skipped conflicting directory entry '{}' because the first indexed entry is a file.", raw.key);
            }
            continue;
        }

        ArchiveEntry entry{};
        entry.isDirectory   = raw.isDirectory;
        entry.sizeBytes     = raw.isDirectory ? 0 : raw.sizeBytes;
        entry.lastWriteTime = raw.lastWriteTime;
        entry.itemIndex     = raw.itemIndex;

        if (outEntries.contains(raw.key))
        {
            Debug::Warning(L"FileSystem7z: skipped duplicate archive entry '{}'; the first indexed entry wins.", raw.key);
            continue;
        }

        if (outEntries.size() >= kMaxIndexItems || ! reserveIndexedText(raw.key, parent))
        {
            return HRESULT_FROM_WIN32(ERROR_FILE_TOO_LARGE);
        }
        outEntries.emplace(raw.key, entry);
        outChildren[parent].push_back(raw.key);
    }

    size_t sortedDirectoryCount = 0u;
    for (auto& [_, list] : outChildren)
    {
        if ((sortedDirectoryCount % 64u) == 0u)
        {
            progressHr = checkProgress(static_cast<uint64_t>(numItems) + raws.size(), static_cast<uint64_t>(numItems) + raws.size());
            if (FAILED(progressHr))
            {
                return progressHr;
            }
        }
        ++sortedDirectoryCount;
        std::sort(list.begin(), list.end());
        list.erase(std::unique(list.begin(), list.end()), list.end());
    }

    return checkProgress(static_cast<uint64_t>(numItems) + raws.size(), static_cast<uint64_t>(numItems) + raws.size());
}
