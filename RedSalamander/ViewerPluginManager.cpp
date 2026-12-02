#include "Framework.h"

#include "ViewerPluginManager.h"

#include <algorithm>
#include <cwctype>
#include <format>
#include <limits>
#include <unordered_set>

#include "Helpers.h"
#include "HostServices.h"
#include "LocalizationManager.h"
#include "PlugInterfaces/Factory.h"
#include "SettingsStore.h"
#ifdef ENABLE_TESTS
#include "SelfTest/Common/Common.Tests.Runner.h"
#endif

namespace
{
using CreateFactoryFunc                = HRESULT(__stdcall*)(REFIID, const FactoryOptions*, IHost*, const wchar_t* pluginId, void**);
using EnumeratePluginsFunc             = HRESULT(__stdcall*)(REFIID, const PluginMetaData** metaData, unsigned int* count);
using GetConfigurationSchemaExportFunc = HRESULT(__stdcall*)(REFIID, const wchar_t* pluginId, const char** schemaJsonUtf8);

bool IsDllPath(const std::filesystem::path& path) noexcept
{
    if (path.empty())
    {
        return false;
    }

    std::error_code ec;
    if (! std::filesystem::is_regular_file(path, ec))
    {
        return false;
    }

    const std::wstring ext = path.extension().wstring();
    return _wcsicmp(ext.c_str(), L".dll") == 0;
}

std::wstring SafeCoalesce(const wchar_t* value) noexcept
{
    return value ? std::wstring(value) : std::wstring();
}

std::string SafeCoalesce(const char* value) noexcept
{
    return value ? std::string(value) : std::string();
}

HRESULT RegisterPluginResourceOwner(const std::filesystem::path& path, HINSTANCE module) noexcept
{
    const std::wstring ownerName = path.stem().wstring();
    if (ownerName.empty())
    {
        return E_INVALIDARG;
    }

    return Localization::RegisterResourceOwner(ownerName, module);
}

bool IsValidShortId(std::wstring_view shortId) noexcept
{
    if (shortId.empty())
    {
        return false;
    }

    for (wchar_t ch : shortId)
    {
        if (std::iswalnum(static_cast<wint_t>(ch)) == 0)
        {
            return false;
        }
    }

    return true;
}

std::wstring ToLowerInvariant(std::wstring_view text)
{
    std::wstring lowered(text);
    std::transform(lowered.begin(), lowered.end(), lowered.begin(), [](wchar_t ch) { return static_cast<wchar_t>(std::towlower(static_cast<wint_t>(ch))); });
    return lowered;
}

bool EqualsNoCase(std::wstring_view a, std::wstring_view b) noexcept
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

void RemoveStringFromVector(std::vector<std::wstring>& values, std::wstring_view needle)
{
    values.erase(std::remove_if(values.begin(), values.end(), [&](const std::wstring& v) { return EqualsNoCase(v, needle); }), values.end());
}

HRESULT ApplyConfigurationFromSettings(IInformations& infos, std::wstring_view pluginId, const Common::Settings::Settings& settings) noexcept
{
    if (pluginId.empty())
    {
        return S_FALSE;
    }

    const auto it = settings.plugins.configurationByPluginId.find(std::wstring(pluginId));
    if (it == settings.plugins.configurationByPluginId.end())
    {
        return infos.SetConfiguration(nullptr);
    }

    const Common::Settings::JsonValue& configValue = it->second;
    if (std::holds_alternative<std::monostate>(configValue.value))
    {
        return infos.SetConfiguration(nullptr);
    }

    std::string configText;
    const HRESULT serializeHr = Common::Settings::SerializeJsonValue(configValue, configText);
    if (FAILED(serializeHr))
    {
        Debug::Warning(L"Failed to serialize viewer plugin configuration JSON for '{}' (hr=0x{:08X}); configuration will be ignored.",
                       std::wstring(pluginId),
                       static_cast<unsigned long>(serializeHr));
        return infos.SetConfiguration(nullptr);
    }

    const HRESULT setHr = infos.SetConfiguration(configText.empty() ? nullptr : configText.c_str());
    if (FAILED(setHr))
    {
        // A plugin that rejects its persisted configuration silently reverts to its compiled
        // defaults, which reads to the user as a setting that will not stick. Say so once here;
        // callers deliberately continue with defaults rather than failing plugin creation.
        Debug::Warning(L"Viewer plugin '{}' rejected its persisted configuration (hr=0x{:08X}); compiled defaults are in effect.",
                       std::wstring(pluginId),
                       static_cast<unsigned long>(setHr));
    }
    return setHr;
}

[[nodiscard]] const wchar_t* RequestedPluginIdPtr(const ViewerPluginManager::PluginEntry& entry) noexcept
{
    if (! entry.factoryPluginId.empty())
    {
        return entry.factoryPluginId.c_str();
    }

    if (! entry.id.empty())
    {
        return entry.id.c_str();
    }

    return nullptr;
}
} // namespace

ViewerPluginManager& ViewerPluginManager::GetInstance() noexcept
{
    static ViewerPluginManager instance;
    return instance;
}

HRESULT ViewerPluginManager::Initialize(Common::Settings::Settings& settings) noexcept
{
    if (_initialized)
    {
        return S_OK;
    }

    _exeDir = GetExecutableDirectory();
    if (_exeDir.empty())
    {
        Debug::ErrorWithLastError(L"Failed to get executable directory.");
        return E_FAIL;
    }

    const HRESULT hr = Refresh(settings);
    if (FAILED(hr))
    {
        Debug::Error(L"Failed to discover viewer plugins (hr=0x{:08X}).", static_cast<unsigned long>(hr));
        return hr;
    }

    _initialized = true;
    return S_OK;
}

void ViewerPluginManager::Shutdown(Common::Settings::Settings& /*settings*/) noexcept
{
    if (! _initialized)
    {
        return;
    }

    UnloadAll(ModuleUnloadMode::ProcessShutdown);
    SweepDeferredUnloadEntries(ModuleUnloadMode::ProcessShutdown);
    _plugins.clear();
    _deferredUnloadEntries.clear();
    _exeDir.clear();
    _initialized = false;
}

HRESULT ViewerPluginManager::Refresh(Common::Settings::Settings& settings) noexcept
{
    return Discover(settings);
}

const std::vector<ViewerPluginManager::PluginEntry>& ViewerPluginManager::GetPlugins() const noexcept
{
    return _plugins;
}

HRESULT ViewerPluginManager::CreateViewerInstance(std::wstring_view pluginId,
                                                  Common::Settings::Settings& settings,
                                                  wil::com_ptr_nothrow<IViewer>& outViewer) noexcept
{
    outViewer.reset();

    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    if (entry->type != PluginType::Viewer || entry->disabled)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }
    if (entry->unloadDeferred || IsPluginPathDeferred(entry->path))
    {
        const HRESULT loadHr = EnsureLoaded(*entry);
        if (FAILED(loadHr))
            return loadHr;
    }
    if (! entry->loadable || ! entry->module || ! entry->createFactory)
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(entry->createFactory);
#pragma warning(pop)

    wil::com_ptr_nothrow<IViewer> viewer;
    const HRESULT createHr = createFactory(__uuidof(IViewer), &options, GetHostServices(), RequestedPluginIdPtr(*entry), viewer.put_void());
    if (FAILED(createHr))
    {
        return createHr;
    }

    wil::com_ptr_nothrow<IInformations> infos;
    const HRESULT qiHr = viewer->QueryInterface(__uuidof(IInformations), infos.put_void());
    if (SUCCEEDED(qiHr) && infos)
    {
        static_cast<void>(ApplyConfigurationFromSettings(*infos, entry->id, settings));
    }

    outViewer = std::move(viewer);
    return S_OK;
}

HRESULT ViewerPluginManager::CreateTerminalInstance(std::wstring_view pluginId,
                                                    Common::Settings::Settings& settings,
                                                    wil::com_ptr_nothrow<ITerminal>& outTerminal) noexcept
{
    outTerminal.reset();

    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }
    if (entry->type != PluginType::Terminal || entry->disabled)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }
    if (entry->unloadDeferred || IsPluginPathDeferred(entry->path))
    {
        const HRESULT loadHr = EnsureLoaded(*entry);
        if (FAILED(loadHr))
            return loadHr;
    }
    if (! entry->loadable || ! entry->module || ! entry->createFactory)
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(entry->createFactory);
#pragma warning(pop)

    wil::com_ptr_nothrow<ITerminal> terminal;
    const HRESULT createHr = createFactory(__uuidof(ITerminal), &options, GetHostServices(), RequestedPluginIdPtr(*entry), terminal.put_void());
    if (FAILED(createHr))
    {
        return createHr;
    }

    wil::com_ptr_nothrow<IInformations> infos;
    const HRESULT qiHr = terminal->QueryInterface(__uuidof(IInformations), infos.put_void());
    if (SUCCEEDED(qiHr) && infos)
    {
        static_cast<void>(ApplyConfigurationFromSettings(*infos, entry->id, settings));
    }

    outTerminal = std::move(terminal);
    return S_OK;
}

HRESULT ViewerPluginManager::DisablePlugin(std::wstring_view pluginId, Common::Settings::Settings& settings) noexcept
{
    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    if (entry->id.empty())
    {
        return E_INVALIDARG;
    }

    if (! entry->disabled)
    {
        entry->disabled = true;
        settings.plugins.disabledPluginIds.push_back(entry->id);
    }

    return S_OK;
}

HRESULT ViewerPluginManager::EnablePlugin(std::wstring_view pluginId, Common::Settings::Settings& settings) noexcept
{
    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    if (entry->id.empty())
    {
        return E_INVALIDARG;
    }

    if (entry->disabled)
    {
        entry->disabled = false;
        RemoveStringFromVector(settings.plugins.disabledPluginIds, entry->id);
    }

    return EnsureLoaded(*entry);
}

HRESULT ViewerPluginManager::AddCustomPluginPath(const std::filesystem::path& path, Common::Settings::Settings& settings) noexcept
{
    if (path.empty())
    {
        return E_INVALIDARG;
    }

    const auto exists =
        std::find(settings.plugins.customPluginPaths.begin(), settings.plugins.customPluginPaths.end(), path) != settings.plugins.customPluginPaths.end();
    if (exists)
    {
        return Refresh(settings);
    }

    if (! IsDllPath(path))
    {
        return E_INVALIDARG;
    }

    if (IsPluginPathDeferred(path))
    {
        SweepDeferredUnloadEntries(ModuleUnloadMode::FreeLibrary);
        if (IsPluginPathDeferred(path))
        {
            return HRESULT_FROM_WIN32(ERROR_BUSY);
        }
    }

    const HRESULT refreshHr = Refresh(settings);
    if (FAILED(refreshHr))
    {
        return refreshHr;
    }

    PluginEntry probe;
    probe.origin = PluginOrigin::Custom;
    probe.path   = path;

    const HRESULT probeHr = EnsureLoaded(probe);
    if (FAILED(probeHr))
    {
        return probeHr;
    }

    if (probe.id.empty())
    {
        return E_INVALIDARG;
    }

    if (FindPluginById(probe.id))
    {
        return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
    }

    settings.plugins.customPluginPaths.push_back(path);
    return Refresh(settings);
}

HRESULT ViewerPluginManager::ValidateConfiguration(std::wstring_view pluginId, std::string_view configurationJsonUtf8) noexcept
{
    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    const HRESULT loadHr = EnsureLoaded(*entry);
    if (FAILED(loadHr))
    {
        return loadHr;
    }
    if (! entry->module || ! entry->createFactory)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(entry->createFactory);
#pragma warning(pop)

    const IID& requestedInterface = entry->type == PluginType::Terminal ? __uuidof(ITerminal) : __uuidof(IViewer);
    wil::com_ptr_nothrow<IUnknown> instance;
    const HRESULT createHr = createFactory(requestedInterface, &options, GetHostServices(), RequestedPluginIdPtr(*entry), instance.put_void());
    if (FAILED(createHr))
    {
        return createHr;
    }

    wil::com_ptr_nothrow<IInformations> infos;
    const HRESULT qiHr = instance->QueryInterface(__uuidof(IInformations), infos.put_void());
    if (FAILED(qiHr) || ! infos)
    {
        return qiHr;
    }

    const std::string configText(configurationJsonUtf8);
    return infos->SetConfiguration(configText.empty() ? nullptr : configText.c_str());
}

HRESULT ViewerPluginManager::GetConfigurationSchema(std::wstring_view pluginId, Common::Settings::Settings& settings, std::string& outSchemaJsonUtf8) noexcept
{
    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    const HRESULT hr = EnsureLoaded(*entry);
    if (FAILED(hr))
    {
        return hr;
    }

    if (! entry->module || ! entry->createFactory)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto getConfigurationSchema =
        reinterpret_cast<GetConfigurationSchemaExportFunc>(GetProcAddress(entry->module.get(), "RedSalamanderGetConfigurationSchema"));
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(entry->createFactory);
#pragma warning(pop)

    if (getConfigurationSchema)
    {
        const wchar_t* requestedPluginId = entry->factoryPluginId.empty() ? nullptr : entry->factoryPluginId.c_str();
        const char* schema               = nullptr;
        const IID& requestedInterface    = entry->type == PluginType::Terminal ? __uuidof(ITerminal) : __uuidof(IViewer);
        const HRESULT schemaHr           = getConfigurationSchema(requestedInterface, requestedPluginId, &schema);
        if (SUCCEEDED(schemaHr))
        {
            outSchemaJsonUtf8 = SafeCoalesce(schema);
            return S_OK;
        }
    }

    const IID& requestedInterface = entry->type == PluginType::Terminal ? __uuidof(ITerminal) : __uuidof(IViewer);
    wil::com_ptr_nothrow<IUnknown> instance;
    const HRESULT createHr = createFactory(requestedInterface, &options, GetHostServices(), RequestedPluginIdPtr(*entry), instance.put_void());
    if (FAILED(createHr))
    {
        return createHr;
    }

    wil::com_ptr_nothrow<IInformations> infos;
    const HRESULT qiHr = instance->QueryInterface(__uuidof(IInformations), infos.put_void());
    if (FAILED(qiHr) || ! infos)
    {
        return qiHr;
    }

    static_cast<void>(ApplyConfigurationFromSettings(*infos, entry->id, settings));

    const char* schema     = nullptr;
    const HRESULT schemaHr = infos->GetConfigurationSchema(&schema);
    if (FAILED(schemaHr))
    {
        return schemaHr;
    }

    outSchemaJsonUtf8 = SafeCoalesce(schema);
    return S_OK;
}

HRESULT ViewerPluginManager::GetConfiguration(std::wstring_view pluginId, Common::Settings::Settings& settings, std::string& outConfigurationJsonUtf8) noexcept
{
    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    const HRESULT hr = EnsureLoaded(*entry);
    if (FAILED(hr))
    {
        return hr;
    }

    if (! entry->module || ! entry->createFactory)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(entry->createFactory);
#pragma warning(pop)

    const IID& requestedInterface = entry->type == PluginType::Terminal ? __uuidof(ITerminal) : __uuidof(IViewer);
    wil::com_ptr_nothrow<IUnknown> instance;
    const HRESULT createHr = createFactory(requestedInterface, &options, GetHostServices(), RequestedPluginIdPtr(*entry), instance.put_void());
    if (FAILED(createHr))
    {
        return createHr;
    }

    wil::com_ptr_nothrow<IInformations> infos;
    const HRESULT qiHr = instance->QueryInterface(__uuidof(IInformations), infos.put_void());
    if (FAILED(qiHr) || ! infos)
    {
        return qiHr;
    }

    static_cast<void>(ApplyConfigurationFromSettings(*infos, entry->id, settings));

    const char* config  = nullptr;
    const HRESULT cfgHr = infos->GetConfiguration(&config);
    if (FAILED(cfgHr))
    {
        return cfgHr;
    }

    outConfigurationJsonUtf8 = SafeCoalesce(config);
    return S_OK;
}

HRESULT ViewerPluginManager::SetConfiguration(std::wstring_view pluginId, std::string_view configurationJsonUtf8, Common::Settings::Settings& settings) noexcept
{
    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    const HRESULT hr = EnsureLoaded(*entry);
    if (FAILED(hr))
    {
        return hr;
    }

    if (! entry->module || ! entry->createFactory)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(entry->createFactory);
#pragma warning(pop)

    const IID& requestedInterface = entry->type == PluginType::Terminal ? __uuidof(ITerminal) : __uuidof(IViewer);
    wil::com_ptr_nothrow<IUnknown> instance;
    const HRESULT createHr = createFactory(requestedInterface, &options, GetHostServices(), RequestedPluginIdPtr(*entry), instance.put_void());
    if (FAILED(createHr))
    {
        return createHr;
    }

    wil::com_ptr_nothrow<IInformations> infos;
    const HRESULT qiHr = instance->QueryInterface(__uuidof(IInformations), infos.put_void());
    if (FAILED(qiHr) || ! infos)
    {
        return qiHr;
    }

    const std::string configText(configurationJsonUtf8);
    const HRESULT setHr = infos->SetConfiguration(configText.empty() ? nullptr : configText.c_str());
    if (FAILED(setHr))
    {
        return setHr;
    }

    BOOL something            = FALSE;
    const HRESULT saveCheckHr = infos->SomethingToSave(&something);
    if (SUCCEEDED(saveCheckHr) && ! something)
    {
        settings.plugins.configurationByPluginId.erase(entry->id);
        return S_OK;
    }

    const char* persistedConfig     = nullptr;
    const HRESULT getHr             = infos->GetConfiguration(&persistedConfig);
    const std::string persistedText = SUCCEEDED(getHr) ? SafeCoalesce(persistedConfig) : configText;

    Common::Settings::JsonValue persistedValue;
    HRESULT parseHr = Common::Settings::ParseJsonValue(persistedText, persistedValue);
    if (FAILED(parseHr))
    {
        parseHr = Common::Settings::ParseJsonValue(configText, persistedValue);
        if (FAILED(parseHr))
        {
            Debug::Warning(L"Failed to parse viewer plugin configuration JSON for '{}' (hr=0x{:08X}); configuration will not be persisted.",
                           entry->id,
                           static_cast<unsigned long>(parseHr));
            return S_OK;
        }
    }

    settings.plugins.configurationByPluginId[entry->id] = std::move(persistedValue);
    return S_OK;
}

HRESULT ViewerPluginManager::TestPlugin(std::wstring_view pluginId) noexcept
{
    PluginEntry* entry = FindPluginById(pluginId);
    if (! entry)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    return EnsureLoaded(*entry);
}

std::filesystem::path ViewerPluginManager::GetExecutableDirectory() noexcept
{
    wil::unique_cotaskmem_string modulePath;
    const HRESULT hr = wil::GetModuleFileNameW<wil::unique_cotaskmem_string>(nullptr, modulePath);
    if (FAILED(hr) || ! modulePath)
    {
        return {};
    }
    return std::filesystem::path(modulePath.get()).parent_path();
}

std::filesystem::path ViewerPluginManager::GetOptionalPluginsDirectory() noexcept
{
    if (_exeDir.empty())
    {
        return {};
    }
    return _exeDir / L"Plugins";
}

std::optional<size_t> ViewerPluginManager::FindPluginIndexById(std::wstring_view pluginId) const noexcept
{
    if (pluginId.empty())
    {
        return std::nullopt;
    }

    for (size_t i = 0; i < _plugins.size(); ++i)
    {
        if (EqualsNoCase(_plugins[i].id, pluginId))
        {
            return i;
        }
    }

    return std::nullopt;
}

ViewerPluginManager::PluginEntry* ViewerPluginManager::FindPluginById(std::wstring_view pluginId) noexcept
{
    const std::optional<size_t> index = FindPluginIndexById(pluginId);
    if (! index.has_value())
    {
        return nullptr;
    }

    return &_plugins[index.value()];
}

const ViewerPluginManager::PluginEntry* ViewerPluginManager::FindPluginById(std::wstring_view pluginId) const noexcept
{
    const std::optional<size_t> index = FindPluginIndexById(pluginId);
    if (! index.has_value())
    {
        return nullptr;
    }

    return &_plugins[index.value()];
}

HRESULT ViewerPluginManager::Discover(Common::Settings::Settings& settings) noexcept
{
    SweepDeferredUnloadEntries(ModuleUnloadMode::FreeLibrary);
    UnloadAll(ModuleUnloadMode::FreeLibrary);
    _plugins.clear();

    if (_exeDir.empty())
    {
        _exeDir = GetExecutableDirectory();
    }

    if (_exeDir.empty())
    {
        return E_FAIL;
    }

    std::unordered_set<std::wstring> disabledIds;
    disabledIds.reserve(settings.plugins.disabledPluginIds.size());
    for (const auto& id : settings.plugins.disabledPluginIds)
    {
        if (! id.empty())
        {
            disabledIds.insert(ToLowerInvariant(id));
        }
    }

    struct Candidate
    {
        PluginOrigin origin = PluginOrigin::Embedded;
        PluginType type     = PluginType::Viewer;
        std::filesystem::path path;
    };

    std::vector<Candidate> candidates;
    std::unordered_set<std::wstring> seenPaths;
    seenPaths.reserve(static_cast<size_t>(8) + settings.plugins.customPluginPaths.size());

    const auto tryAddCandidate = [&](PluginOrigin origin, PluginType type, const std::filesystem::path& path)
    {
        if (path.empty())
        {
            return;
        }

        const std::wstring key = ToLowerInvariant(path.wstring());
        if (! seenPaths.insert(key).second)
        {
            return;
        }

        candidates.push_back({origin, type, path});
    };

    const std::filesystem::path embeddedDir = _exeDir / L"Plugins";
    tryAddCandidate(PluginOrigin::Embedded, PluginType::Viewer, embeddedDir / L"ViewerText.dll");
    tryAddCandidate(PluginOrigin::Embedded, PluginType::Viewer, embeddedDir / L"ViewerSpace.dll");
    tryAddCandidate(PluginOrigin::Embedded, PluginType::Viewer, embeddedDir / L"ViewerImgRaw.dll");
    tryAddCandidate(PluginOrigin::Embedded, PluginType::Terminal, embeddedDir / L"Terminal.dll");

    const std::filesystem::path optionalDir = GetOptionalPluginsDirectory();
    std::error_code ec;
    if (! optionalDir.empty() && std::filesystem::exists(optionalDir, ec))
    {
        std::filesystem::directory_iterator item(optionalDir, ec);
        const std::filesystem::directory_iterator end;
        while (! ec && item != end)
        {
            const std::filesystem::path p = item->path();
            if (IsDllPath(p))
            {
                tryAddCandidate(PluginOrigin::Optional, PluginType::Viewer, p);
            }

            item.increment(ec);
        }
    }

    for (const auto& p : settings.plugins.customPluginPaths)
    {
        tryAddCandidate(PluginOrigin::Custom, PluginType::Viewer, p);
    }

    std::unordered_set<std::wstring> seenIds;
    std::unordered_set<std::wstring> seenShortIds;

    for (const PluginEntry& deferredEntry : _deferredUnloadEntries)
    {
        AddDeferredPlaceholder(deferredEntry);
        // Retained module metadata predates this refresh; current settings govern new creation.
        _plugins.back().disabled = ! deferredEntry.id.empty() && disabledIds.contains(ToLowerInvariant(deferredEntry.id));
        if (! deferredEntry.id.empty())
        {
            seenIds.insert(ToLowerInvariant(deferredEntry.id));
        }
        if (! deferredEntry.shortId.empty())
        {
            seenShortIds.insert(ToLowerInvariant(deferredEntry.shortId));
        }
    }

    const auto addLoadedEntry = [&](PluginEntry&& entry)
    {
        const std::wstring idKey    = ToLowerInvariant(entry.id);
        const std::wstring shortKey = ToLowerInvariant(entry.shortId);

        entry.disabled = ! entry.id.empty() && disabledIds.contains(idKey);

        bool conflict = false;

        if (entry.id.empty())
        {
            entry.loadError = L"Plugin id is missing.";
            conflict        = true;
        }
        else if (seenIds.contains(idKey))
        {
            entry.loadError = std::format(L"Duplicate plugin id '{}'.", entry.id);
            conflict        = true;
        }

        if (entry.shortId.empty())
        {
            entry.loadError = L"Short id is missing.";
            conflict        = true;
        }
        else if (seenShortIds.contains(shortKey))
        {
            entry.loadError = std::format(L"Duplicate short id '{}'.", entry.shortId);
            conflict        = true;
        }

        if (conflict)
        {
            entry.loadable = false;
            if (! Unload(entry, ModuleUnloadMode::FreeLibrary))
            {
                _deferredUnloadEntries.push_back(std::move(entry));
                AddDeferredPlaceholder(_deferredUnloadEntries.back());
            }
            return;
        }

        seenIds.insert(idKey);
        seenShortIds.insert(shortKey);

        if (entry.disabled)
        {
            if (! Unload(entry, ModuleUnloadMode::FreeLibrary))
            {
                _deferredUnloadEntries.push_back(std::move(entry));
                AddDeferredPlaceholder(_deferredUnloadEntries.back());
                return;
            }
        }

        _plugins.push_back(std::move(entry));
    };

    const auto tryLoadAndAddEntry = [&](PluginEntry&& entry)
    {
        const HRESULT loadHr = EnsureLoaded(entry);
        if (FAILED(loadHr))
        {
            if (loadHr == E_NOINTERFACE)
            {
                return;
            }

            if (loadHr == HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND))
            {
                // Not a viewer plugin (may be another RedSalamander plugin type).
                return;
            }

            return;
        }

        addLoadedEntry(std::move(entry));
    };

    for (const Candidate& candidate : candidates)
    {
        if (! IsDllPath(candidate.path))
        {
            continue;
        }

        if (IsPluginPathDeferred(candidate.path))
        {
            continue;
        }

        bool handledAsMulti           = false;
        bool isRequestedType          = true;
        const IID& requestedInterface = candidate.type == PluginType::Terminal ? __uuidof(ITerminal) : __uuidof(IViewer);

        wil::unique_hmodule probe(LoadLibraryExW(candidate.path.c_str(), nullptr, LOAD_WITH_ALTERED_SEARCH_PATH));
        if (probe)
        {
#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
            const auto enumerate = reinterpret_cast<EnumeratePluginsFunc>(GetProcAddress(probe.get(), "RedSalamanderEnumeratePlugins"));
#pragma warning(pop)
            if (enumerate)
            {
                const PluginMetaData* metaData = nullptr;
                unsigned int count             = 0;
                const HRESULT enumHr           = enumerate(requestedInterface, &metaData, &count);
                if (enumHr == E_NOINTERFACE)
                {
                    isRequestedType = false;
                }
                else if (SUCCEEDED(enumHr))
                {
                    handledAsMulti = true;
                    if (! IsValidEnumeratedPluginRange(metaData, count))
                    {
                        Debug::Warning(L"Viewer plugin '{}' reported an invalid metadata range (pointer={}, count={}); the module was rejected.",
                                       candidate.path.wstring(),
                                       metaData != nullptr,
                                       count);
                    }
                    else
                    {
                        for (unsigned int i = 0; i < count; ++i)
                        {
                            PluginEntry entry;
                            entry.origin          = candidate.origin;
                            entry.type            = candidate.type;
                            entry.path            = candidate.path;
                            entry.factoryPluginId = SafeCoalesce(metaData[i].id);
                            tryLoadAndAddEntry(std::move(entry));
                        }
                    }
                }
                else
                {
                    handledAsMulti = true;
                    Debug::Warning(L"Viewer plugin '{}' enumeration failed (hr=0x{:08X}); the module was rejected.",
                                   candidate.path.wstring(),
                                   static_cast<unsigned long>(enumHr));
                }
            }
        }

        if (! isRequestedType)
        {
            continue;
        }

        if (handledAsMulti)
        {
            continue;
        }

        PluginEntry entry;
        entry.origin = candidate.origin;
        entry.type   = candidate.type;
        entry.path   = candidate.path;
        tryLoadAndAddEntry(std::move(entry));
    }

    const auto byOriginNameId = [](const PluginEntry& a, const PluginEntry& b)
    {
        if (a.origin != b.origin)
        {
            return static_cast<int>(a.origin) < static_cast<int>(b.origin);
        }

        const std::wstring an = a.name.empty() ? a.path.filename().wstring() : a.name;
        const std::wstring bn = b.name.empty() ? b.path.filename().wstring() : b.name;

        const int cmp = _wcsicmp(an.c_str(), bn.c_str());
        if (cmp != 0)
        {
            return cmp < 0;
        }

        return a.id < b.id;
    };

    std::sort(_plugins.begin(), _plugins.end(), byOriginNameId);

    const bool hasLoadablePlugin = std::any_of(_plugins.begin(), _plugins.end(), [](const PluginEntry& entry) { return entry.loadable; });
    if (! hasLoadablePlugin)
    {
        Debug::Error(L"Viewer plugin discovery found zero loadable plugins under '{}'.", (_exeDir / L"Plugins").wstring());
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    return S_OK;
}

HRESULT ViewerPluginManager::EnsureLoaded(PluginEntry& entry) noexcept
{
    if (entry.module && entry.createFactory && entry.loadable)
    {
        return S_OK;
    }

    if (entry.unloadDeferred || IsPluginPathDeferred(entry.path))
    {
        SweepDeferredUnloadEntries(ModuleUnloadMode::FreeLibrary);
        if (IsPluginPathDeferred(entry.path))
        {
            entry.loadError = PluginModuleLifecycle::kDeferredUnloadError;
            return HRESULT_FROM_WIN32(ERROR_BUSY);
        }
        entry.unloadDeferred = false;
    }

    entry.loadable = false;
    entry.loadError.clear();
    if (entry.module)
    {
        Localization::UnregisterResourceOwner(entry.module.get());
    }
    entry.module.reset();
    entry.createFactory = nullptr;

    if (entry.path.empty())
    {
        entry.loadError = L"Plugin path is empty.";
        return E_INVALIDARG;
    }

    wil::unique_hmodule module(LoadLibraryExW(entry.path.c_str(), nullptr, LOAD_WITH_ALTERED_SEARCH_PATH));
    if (! module)
    {
        const DWORD lastError = GetLastError();
        entry.loadError       = std::format(L"LoadLibraryExW failed (0x{:08X}).", lastError);
        return HRESULT_FROM_WIN32(lastError);
    }

    const HRESULT registerHr = RegisterPluginResourceOwner(entry.path, module.get());
    if (FAILED(registerHr))
    {
        entry.loadError = std::format(L"RegisterResourceOwner failed (0x{:08X}).", static_cast<unsigned int>(registerHr));
        return registerHr;
    }
    bool keepResourceOwnerRegistered = false;
    auto unregisterOnFailure         = wil::scope_exit([&]() noexcept
    {
        if (! keepResourceOwnerRegistered)
        {
            Localization::UnregisterResourceOwner(module.get());
        }
    });

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(GetProcAddress(module.get(), "RedSalamanderCreate"));
    const auto enumerate     = reinterpret_cast<EnumeratePluginsFunc>(GetProcAddress(module.get(), "RedSalamanderEnumeratePlugins"));
#pragma warning(pop)
    if (! createFactory)
    {
        DWORD lastError = GetLastError();
        if (lastError == ERROR_SUCCESS)
        {
            lastError = ERROR_PROC_NOT_FOUND;
        }
        entry.loadError = L"Missing RedSalamanderCreate export.";
        return HRESULT_FROM_WIN32(lastError);
    }

    const auto applyMetaData = [&](const PluginMetaData& meta) noexcept
    {
        entry.id          = SafeCoalesce(meta.id);
        entry.shortId     = SafeCoalesce(meta.shortId);
        entry.name        = SafeCoalesce(meta.name);
        entry.description = SafeCoalesce(meta.description);
        entry.author      = SafeCoalesce(meta.author);
        entry.version     = SafeCoalesce(meta.version);
    };

    if (enumerate)
    {
        const PluginMetaData* metaData = nullptr;
        unsigned int count             = 0;
        const IID& requestedInterface  = entry.type == PluginType::Terminal ? __uuidof(ITerminal) : __uuidof(IViewer);
        const HRESULT enumHr           = enumerate(requestedInterface, &metaData, &count);
        if (enumHr == E_NOINTERFACE)
        {
            return E_NOINTERFACE;
        }
        if (FAILED(enumHr))
        {
            entry.loadError = std::format(L"RedSalamanderEnumeratePlugins failed (hr=0x{:08X}).", static_cast<unsigned long>(enumHr));
            return enumHr;
        }
        if (! IsValidEnumeratedPluginRange(metaData, count))
        {
            entry.loadError =
                std::format(L"RedSalamanderEnumeratePlugins returned an invalid metadata range (pointer={}, count={}).", metaData != nullptr, count);
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        const PluginMetaData* selectedMeta = nullptr;
        if (! entry.factoryPluginId.empty())
        {
            for (unsigned int i = 0; i < count; ++i)
            {
                if (EqualsNoCase(SafeCoalesce(metaData[i].id), entry.factoryPluginId))
                {
                    selectedMeta = &metaData[i];
                    break;
                }
            }
        }
        else if (count == 1)
        {
            selectedMeta = &metaData[0];
        }

        if (! selectedMeta)
        {
            entry.loadError = entry.factoryPluginId.empty() ? L"A multi-plugin module requires a logical plugin id."
                                                            : std::format(L"Enumerated plugin id '{}' was not found.", entry.factoryPluginId);
            return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
        }

        applyMetaData(*selectedMeta);

        if (! entry.factoryPluginId.empty() && ! entry.id.empty() && ! EqualsNoCase(entry.factoryPluginId, entry.id))
        {
            entry.loadError = std::format(L"Plugin id mismatch: requested '{}' but enumerate reported '{}'.", entry.factoryPluginId, entry.id);
            return E_FAIL;
        }

        if (entry.id.empty())
        {
            entry.loadError = L"Plugin id is missing.";
            return E_INVALIDARG;
        }

        if (! IsValidShortId(entry.shortId))
        {
            entry.loadError = std::format(L"Invalid or missing short id '{}'.", entry.shortId);
            return E_INVALIDARG;
        }

        entry.module = std::move(module);
#pragma warning(push)
#pragma warning(disable : 4191) // C4191: 'reinterpret_cast': unsafe conversion between function pointer and 'FARPROC'
        entry.createFactory = reinterpret_cast<FARPROC>(createFactory);
#pragma warning(pop)
        entry.loadable              = true;
        keepResourceOwnerRegistered = true;
        return S_OK;
    }

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

    const IID& requestedInterface = entry.type == PluginType::Terminal ? __uuidof(ITerminal) : __uuidof(IViewer);
    wil::com_ptr_nothrow<IUnknown> instance;
    const HRESULT createHr = createFactory(requestedInterface, &options, GetHostServices(), RequestedPluginIdPtr(entry), instance.put_void());
    if (createHr == E_NOINTERFACE)
    {
        return E_NOINTERFACE;
    }
    if (FAILED(createHr))
    {
        entry.loadError = std::format(L"Factory failed (hr=0x{:08X}).", static_cast<unsigned long>(createHr));
        return createHr;
    }

    wil::com_ptr_nothrow<IInformations> infos;
    const HRESULT qiHr = instance->QueryInterface(__uuidof(IInformations), infos.put_void());
    if (FAILED(qiHr))
    {
        entry.loadError = std::format(L"IInformations not supported (hr=0x{:08X}).", static_cast<unsigned long>(qiHr));
        return qiHr;
    }

    const PluginMetaData* meta = nullptr;
    const HRESULT metaHr       = infos->GetMetaData(&meta);
    if (FAILED(metaHr))
    {
        entry.loadError = std::format(L"GetMetaData failed (hr=0x{:08X}).", static_cast<unsigned long>(metaHr));
        return metaHr;
    }

    if (meta)
    {
        applyMetaData(*meta);
    }

    if (! entry.factoryPluginId.empty() && ! entry.id.empty() && ! EqualsNoCase(entry.factoryPluginId, entry.id))
    {
        entry.loadError = std::format(L"Plugin id mismatch: requested '{}' but instance reported '{}'.", entry.factoryPluginId, entry.id);
        return E_FAIL;
    }

    if (entry.id.empty())
    {
        entry.loadError = L"Plugin id is missing.";
        return E_INVALIDARG;
    }

    if (! IsValidShortId(entry.shortId))
    {
        entry.loadError = std::format(L"Invalid or missing short id '{}'.", entry.shortId);
        return E_INVALIDARG;
    }

    entry.module = std::move(module);
#pragma warning(push)
#pragma warning(disable : 4191) // C4191: 'reinterpret_cast': unsafe conversion between function pointer and 'FARPROC'
    entry.createFactory = reinterpret_cast<FARPROC>(createFactory);
#pragma warning(pop)
    entry.loadable              = true;
    keepResourceOwnerRegistered = true;
    return S_OK;
}

void ViewerPluginManager::UnloadAll(ModuleUnloadMode mode) noexcept
{
    PluginModuleLifecycle::UnloadAll(_plugins,
                                     _deferredUnloadEntries,
                                     mode,
                                     [this](PluginEntry& entry, ModuleUnloadMode unloadMode) noexcept
    {
#ifdef ENABLE_TESTS
        const std::wstring traceId   = entry.id;
        const std::wstring tracePath = entry.path.wstring();
        SelfTest::AppendSelfTestTrace(std::format(L"ViewerPluginManager::UnloadAll: unload begin id='{}' path='{}'", traceId, tracePath));
#endif
        const bool unloaded = Unload(entry, unloadMode);
#ifdef ENABLE_TESTS
        SelfTest::AppendSelfTestTrace(std::format(L"ViewerPluginManager::UnloadAll: unload complete id='{}'", traceId));
#endif
        return unloaded;
    });
}

bool ViewerPluginManager::Unload(PluginEntry& entry, ModuleUnloadMode mode) noexcept
{
    if (! entry.module)
    {
        entry.unloadDeferred = false;
        entry.createFactory  = nullptr;
        return true;
    }

#ifdef ENABLE_TESTS
    SelfTest::AppendSelfTestTrace(std::format(L"ViewerPluginManager::Unload: plugin shutdown begin id='{}'", entry.id));
#endif
    const bool unloaded = PluginModuleLifecycle::UnloadModule(entry.module, mode, entry.path, L"Viewer plugin");
#ifdef ENABLE_TESTS
    SelfTest::AppendSelfTestTrace(std::format(L"ViewerPluginManager::Unload: plugin shutdown complete id='{}'", entry.id));
#endif
    if (! unloaded)
    {
        PluginModuleLifecycle::MarkDeferred(entry);
        entry.createFactory = nullptr;
        return false;
    }
    entry.unloadDeferred = false;
    entry.createFactory  = nullptr;
    return true;
}

void ViewerPluginManager::SweepDeferredUnloadEntries(ModuleUnloadMode mode) noexcept
{
    PluginModuleLifecycle::SweepDeferred(
        _deferredUnloadEntries, mode, [this](PluginEntry& entry, ModuleUnloadMode unloadMode) noexcept { return Unload(entry, unloadMode); });
}

bool ViewerPluginManager::IsPluginPathDeferred(const std::filesystem::path& path) const noexcept
{
    return PluginModuleLifecycle::IsPathDeferred(_deferredUnloadEntries, path);
}

void ViewerPluginManager::AddDeferredPlaceholder(const PluginEntry& entry) noexcept
{
    _plugins.push_back(PluginModuleLifecycle::MakeDeferredPlaceholder(entry));
}
