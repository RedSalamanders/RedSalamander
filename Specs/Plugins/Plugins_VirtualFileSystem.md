# Plugin Interface Specification


## Overview 
The Plugin Interface enables RedSalamander to support multiple file system implementations through a COM-based plugin architecture. This interface abstracts file system operations, allowing seamless integration of local file systems, network shares, virtual file systems, or cloud storage without modifying the core application.

**Key Features:**
- COM-based plugin architecture for binary compatibility
- Single-call directory enumeration with buffer-based results
- File operations (copy/move/delete/rename) with batch support, progress callbacks, and cancellation
- Optional directory invalidation/watch interface used by the host for visible-pane refresh, relocation, and mount retarget
- Optional search interface for plugin-accelerated search
- Cross-compiler compatible (no STL in public interfaces)
- Extensible for future file system types

## Factory Method

Plugins are loaded from dynamic libraries (DLLs on Windows) and instantiated via a factory function. The plugin DLL must export a single entry point that creates COM interface instances.

### Factory Function Signature

```cpp
extern "C" 
{
    PLUGFACTORY_API HRESULT __stdcall RedSalamanderCreate(
        REFIID riid,
        const FactoryOptions* factoryOptions,
        IHost* host,
        const wchar_t* pluginId,
        void** result
    );
}
```

### Optional: Multi-Plugin DLL Support

A single DLL MAY implement **multiple logical plugins** for the same interface type (e.g. one DLL that exposes `ftp`, `sftp`, and `scp` as separate file systems).

To do so, the DLL exports one additional (optional) discovery entry point:

```cpp
extern "C"
{
    // Returns an array of PluginMetaData entries implemented by the DLL for the requested interface type.
    // The array and all strings are owned by the DLL and remain valid until the DLL is unloaded.
    PLUGFACTORY_API HRESULT __stdcall RedSalamanderEnumeratePlugins(
        REFIID riid,
        const PluginMetaData** metaData,
        unsigned int* count
    );

}
```

**Host behavior:**
- If `RedSalamanderEnumeratePlugins` is present, the host calls it during discovery and registers one plugin entry per returned `PluginMetaData` record.
- Because the returned array is borrowed and has no independently verifiable physical length, the host MUST reject a null metadata pointer or a reported count outside `1..kMaxEnumeratedPluginsPerModule` before reserving or indexing the array. Once the enumeration export is present, any failed or invalid enumeration rejects that module for the requested interface; the host MUST NOT reinterpret it as a legacy single-plugin factory.
- When instantiating a plugin entry originating from enumeration, the host calls `RedSalamanderCreate` with `pluginId == metaData[i].id`.
- If `RedSalamanderEnumeratePlugins` is missing, the host treats the DLL as a single-plugin factory and may call `RedSalamanderCreate` with `pluginId == nullptr`.
- Optional-plugin directory discovery runs inside `noexcept` manager entry points and therefore MUST use the non-throwing `directory_iterator::increment(error_code)` form; a directory that becomes unavailable ends that discovery pass without terminating the process.

**Plugin behavior:**
- A successful enumeration MUST return a non-null metadata pointer and between `1` and `kMaxEnumeratedPluginsPerModule` metadata entries.
- `RedSalamanderEnumeratePlugins` MUST return stable metadata pointers for the lifetime of the loaded DLL.
- Because `PluginMetaData` stores raw `const wchar_t*` fields, a multi-plugin DLL MUST only point those fields at backing storage whose lifetime already matches the DLL lifetime. Do not populate `PluginMetaData.name` / `description` / other string fields from temporary or lambda-local `std::wstring` objects.
- `RedSalamanderCreate` MUST return `HRESULT_FROM_WIN32(ERROR_NOT_FOUND)` (or `E_INVALIDARG`) for unknown `pluginId` values.

**Parameters:**
- `riid`: Interface ID to create (**only** `IID_IFileSystem` is creatable via `RedSalamanderCreate`; see UUID below)
- `factoryOptions`: Optional configuration (debug level, etc.)
- `host`: Host services object (caller-owned; remains valid for the lifetime of the created plugin instance)
- `pluginId`: Logical plugin id from `RedSalamanderEnumeratePlugins`; single-plugin DLLs MAY accept `nullptr` or empty
- `result`: [out] Pointer to created interface instance

**Return Value:**
- `S_OK`: Success, `result` contains valid interface pointer
- `E_NOINTERFACE`: Requested interface not supported (including `IFilesInformation` which is not creatable directly)
- `E_POINTER`: `result` is `nullptr`
- `E_OUTOFMEMORY`: Allocation failed

### Module lifetime and unload

Virtual file-system plugins SHOULD keep async work, callbacks, watches, caches, and provider state owned by `IFileSystem` instances. The host releases manager-owned `IFileSystem` / `IInformations` references before invoking optional module shutdown hooks, unregistering resources, and unloading the DLL, so ordinary COM shutdown is the expected quiet point for shipped file-system plugins.

The optional module-level quiet-point exports from `Common/PlugInterfaces/Factory.h` are only appropriate for a file-system plugin that owns DLL-global workers or resources outside all COM instances. They are not required for plugins whose outstanding work is tied to instance methods, cancellation, callbacks, and COM release.

`FileSystemPluginManager` MUST unload existing plugin entries through its centralized quiet-point helper before rediscovery clears the plugin list. During process shutdown, the same helper honors `RedSalamanderPluginRetainModuleUntilProcessExit()` after normal COM instance release and `RedSalamanderPluginShutdown()`.

Unload ownership is per module reference, but exclusion from rediscovery is per DLL path. While any
owner for a multi-plugin DLL remains unload-deferred, the host MUST retain an unload-deferred
placeholder for every known logical alias of that path, including aliases whose own references
were released successfully. Placeholders copy owned identity/presentation metadata and MUST NOT
retain additional COM objects, module pins or pointers into the DLL. Repeated refreshes and partial
sweeps MUST preserve those identities without duplicates; once the final owner unloads, the deferred
metadata is removed and ordinary discovery or on-demand loading may resume.

Before rebuilding the file-system catalog, rediscovery MUST perform one bounded
deferred-unload sweep after releasing all manager-owned entries. A shared DLL's
earlier aliases may have deferred only because later aliases still owned instances;
quiescent aliases MUST remain available in that same refresh. The retry MUST honor
the module's unload veto for genuine external owners or outstanding workers, without
polling, forcing unload or dropping alias metadata.

Runtime settings refresh MUST release pane-owned file-system references first: close live viewers, clear FolderView/NavigationView file-system references and navigation callbacks, then rediscover file-system plugins, rediscover viewer plugins, and reload pane file-system instances. The effective quiet-point sequence is: stop host producers, clear registration callbacks such as `INavigationMenu::SetCallback(nullptr, nullptr)`, cancel/drain watches or provider-owned async work, release COM instances, invoke optional module shutdown, unregister resources, then release the module unless process-shutdown retention is explicitly requested.

Independently unloadable DLLs that use libcurl MUST coordinate through
`Common::CurlRuntime::ProcessLease`. Each DLL acquires one process participant before creating curl handles,
stops new work and drains every easy/share/pool handle at its quiet point, then releases its participant outside
loader lock. Only the final process participant may call `curl_global_cleanup`; unloading or refreshing Curl and
Google Drive independently must leave the surviving DLL able to create and use a curl easy handle.

A file-system threadpool callback that carries an owning module pin from
`AcquireModuleReferenceFromAddress(...)` MUST call
`TransferModulePinToCallbackReturn(instance, modulePin)` at callback entry. The helper transfers ownership to
the Windows threadpool return boundary; destroying the last `wil::unique_hmodule` in plugin callback code can
unmap that code before it returns. COM-apartment setup remains explicit per worker family and is not implied by
the module-pin helper.

Disabling a file-system plugin marks it unavailable for new selection and may switch the active plugin, but it MUST NOT `FreeLibrary` a loaded file-system DLL immediately because folders, navigation views, compare/search, or file-operation code may still hold external `IFileSystem` references. A later rediscovery or process shutdown performs centralized unload once the manager is closing plugin entries.

`builtin/file-system-s3` / `builtin/file-system-s3table` are the shipped exception that request process-shutdown module retention: AWS SDK lifetime is reference-counted by successfully initialized instances and I/O objects, and the DLL remains mapped until OS process teardown to avoid documented AWS CRT late-thread execution after dependency unload. Runtime refresh is nevertheless explicit: shutdown rejects new AWS acquisitions and starts pending multipart-abort reconciliation; `RedSalamanderPluginCanUnloadNow()` remains false until cleanup is drained, the final owner is released, and `Aws::ShutdownAPI` has returned. A failed `Aws::InitAPI` transition is factory-visible and keeps the partially initialized module non-unloadable.

**Interface discovery:**
- The factory only creates `IFileSystem`.
- The host obtains `IFileSystemSearch` via `QueryInterface` on the `IFileSystem` instance.
- The host may query for `INavigationMenu` and `IDriveInfo` for NavigationView integration; plugins may return `E_NOINTERFACE`.
- If a plugin does not support search, `QueryInterface` must return `E_NOINTERFACE`.
- File operations are part of `IFileSystem` and return `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)` when not supported.

### FactoryOptions Structure

```cpp
enum DebugLevel : uint32_t
{
    DEBUG_LEVEL_NONE = 0,
    DEBUG_LEVEL_ERROR = 1,
    DEBUG_LEVEL_WARNING = 2,
    DEBUG_LEVEL_INFORMATION = 3,
} DebugLevel;

typedef struct FactoryOptions
{
    DebugLevel debugLevel;  // Diagnostic output verbosity
} FactoryOptions;
```

**Note:** The `FactoryOptions` pointer may be `nullptr` for default behavior. Debug level only affects diagnostic output and does not impact functionality.

**Current reference plugin behavior (FileSystem.dll):**
- The shipped/reference `Plugins/FileSystem/Factory.cpp` currently ignores `factoryOptions` (parameter is unused), but the parameter remains part of the ABI for future plugins.

## Plugin Interfaces

### 0. IInformations Interface (metadata + configuration)

**UUID:** `{d6f85c49-3a9c-4e1c-8f3f-6b8cc3b83c62}`

Plugins MUST implement `IInformations` and expose it via `QueryInterface` on the `IFileSystem` instance.

```cpp
typedef struct PluginMetaData
{
    // Stable plugin identifier (non-localized, long form).
    // Examples: "builtin/file-system", "builtin/file-system-dummy", "user/my-plugin".
    const wchar_t* id;
    // Short identifier used as the NavigationView path prefix: `<shortId>:<path>`.
    // Examples: "file", "fk", "ftp", "s3".
    // Must not be a single alphabetic character (reserved for Windows drive letters like "C:").
    const wchar_t* shortId;
    // Localized display name for UI.
    const wchar_t* name;
    // Localized description for "About" UI.
    const wchar_t* description;
    // Optional author/organization (may be nullptr).
    const wchar_t* author;
    // Optional version string (may be nullptr).
    const wchar_t* version;
} PluginMetaData;

interface __declspec(uuid("d6f85c49-3a9c-4e1c-8f3f-6b8cc3b83c62"))
	         __declspec(novtable)
	         IInformations : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE GetMetaData(const PluginMetaData** metaData) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE GetConfigurationSchema(const char** schemaJsonUtf8) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE SetConfiguration(const char* configurationJsonUtf8) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE GetConfiguration(const char** configurationJsonUtf8) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE SomethingToSave(BOOL* pSomethingToSave) noexcept = 0;
};
```

**Ownership / lifetime:**
- All returned pointers are owned by the plugin object; the host MUST NOT free them.
- Returned pointers remain valid until the next call to the same method or until the COM object is released.

**Path prefix (host UI contract):**
- Hosts route navigation based on the **short ID** prefix: `<pluginShortId>:<pluginPath>`.
- Example: `fk:/` selects plugin `fk` and passes `/` to `IFileSystem::ReadDirectoryInfo`.
- Long IDs are used for persistence (settings, enable/disable, configuration keys); both long IDs and short IDs must be globally unique. A conflicting plugin is rejected and logged.
- ID comparisons are case-insensitive; `file` and `File` are considered the same ID.

#### Configuration schema contract

`GetConfigurationSchema()` returns a JSON/JSON5 object (UTF-8 string) describing fields for a dynamic configuration dialog:

```json5
{
  "version": 1,
  "title": "My Plugin",
  "fields": [
    {
      "key": "displayName",
      "label": "Display Name",
      "type": "text",
      "default": "Hello",
      "description": "Shown in the UI title bar."
    },
    {
      "key": "maxItems",
      "label": "Max Items",
      "type": "value",
      "default": 10,
      "min": 0,
      "max": 200,
      "description": "Upper bound for items returned by the plugin."
    },
    {
      "key": "halfSize",
      "label": "Half size",
      "type": "bool",
      "default": true,
      "description": "Decode at half resolution for faster load and lower memory use."
    },
    {
      "key": "mode", "label": "Mode", "type": "option", "default": "fast",
      "options": [ { "value": "fast", "label": "Fast" }, { "value": "safe", "label": "Safe" } ],
      "description": "Fast favors speed; Safe favors reliability."
    },
    {
      "key": "features", "label": "Features", "type": "selection",
      "options": [ { "value": "a", "label": "Feature A" }, { "value": "b", "label": "Feature B" } ],
      "default": ["a"],
      "description": "Toggle optional capabilities."
    }
  ]
}
```

Field types:
- `text`: single-line edit control (stored as string)
- `value`: numeric input (stored as integer)
- `bool`: boolean toggle (stored as boolean)
- `option`: radio group (stored as string, must match one of `options[].value`)
- `selection`: checkbox list (stored as string array of selected `options[].value`)
- `description` (optional): explanatory text rendered under the control along with defaults/min/max.
- `x-ui-hidden` (optional, boolean): keeps the field in the plugin JSON configuration but hides it from host-rendered editors; hosts MUST preserve the current/default value when saving visible fields so hidden settings are not dropped.

`GetConfiguration()` / `SetConfiguration()` exchange a JSON/JSON5 object (UTF-8 string) keyed by `fields[].key` with values matching the declared types.

`SetConfiguration()` is transactional. It MUST parse and validate a complete candidate before changing live
settings or clearing caches, preserve unknown object members for forward compatibility, and publish the candidate
only after all validation succeeds. Malformed JSON or a non-object root returns
`HRESULT_FROM_WIN32(ERROR_INVALID_DATA)` and leaves the prior configuration and derived state unchanged.

`SetConfiguration()` MUST accept every value form the plugin's own declared schema can produce. In particular
**a JSON integer is a valid value for any numeric member**: `14` and `14.0` denote the same number, and the shared
plugin-configuration codec (`Common::PluginConfiguration`) serializes a `value` field as a JSON integer, while
`GetConfiguration()` implementations commonly emit a real. Read numeric members through
`Common::Json::GetDoubleMember` / `GetInt64Member` / `GetUInt64Member`, never through a bare `yyjson_get_real`
(which returns `0.0` for integer storage). Because validation is transactional, one member that refuses a legal
spelling of its own default discards the whole candidate, and the plugin silently reverts every other member to
its compiled defaults. `Tests/PluginContractTests` enforces this for every plugin exposing `IInformations`: the
schema's declared defaults, serialized through the shared codec, must be accepted with `S_OK`, and the resulting
`GetConfiguration()` output must itself still satisfy the schema and be re-acceptable.

Hosts MUST NOT persist a plugin configuration the owning plugin has not accepted. A draft editor validates a
candidate through `FileSystemPluginManager::ValidateConfiguration` / `ViewerPluginManager::ValidateConfiguration`
— which run the check on a throwaway instance so no mounted provider or open pane is disturbed — and reports a
rejection to the user instead of saving it. A rejection observed while applying a persisted configuration MUST be
logged (`Debug::Warning`) naming the plugin id and `HRESULT`, because the visible symptom is otherwise only a
setting that appears saved and never takes effect.

Passwords, passphrases, refresh tokens, access tokens, and equivalent credentials MUST NOT be emitted by
`GetConfiguration()` or declared as ordinary persisted schema fields. Connection-scoped secrets use the host
secret service and persisted JSON contains only stable non-secret profile identity/intent. A provider may import
a legacy inline secret for the current session, but it MUST remove that member from the returned configuration,
securely clear superseded/session/cache storage, and never write the secret back.

### 0b. IFileSystemInitialize Interface (optional)

**UUID:** `{a4bdbb56-4f3f-4c1b-9b28-2f4c4a08d7af}`

Plugins MAY implement `IFileSystemInitialize` and expose it via `QueryInterface` on the `IFileSystem` instance.

This interface allows the host to configure a **per-instance** “mount context” (for example: an archive file path, an FTP endpoint, an S3 bucket, etc.) before calling `ReadDirectoryInfo`.

```cpp
interface __declspec(uuid("a4bdbb56-4f3f-4c1b-9b28-2f4c4a08d7af"))
	         __declspec(novtable)
	         IFileSystemInitialize : public IUnknown
{
    // rootPath: plugin-defined mount context (UTF-16, NUL-terminated).
    // optionsJsonUtf8: optional JSON/JSON5 payload (UTF-8, NUL-terminated) for per-instance options (passwords, initial path, etc.).
    virtual HRESULT STDMETHODCALLTYPE Initialize(const wchar_t* rootPath, const char* optionsJsonUtf8) noexcept = 0;
};
```

**Host contract:**
- The host SHOULD call `Initialize()` whenever the mount context changes for a plugin instance.
- The host treats `pluginId + normalized instanceContext` as the logical cache/watch identity for a plugin instance.
- If the host changes the mount context for an existing instance, it MUST re-register that provider under the new logical context and invalidate the old context when it is no longer used.

**Plugin contract:**
- Plugins MUST treat `Initialize()` as setting the base/root context for subsequent `ReadDirectoryInfo` calls.
- Plugins MUST copy any input strings they need to keep; callers own the input buffers.

### 0c. Host Mutation Propagation Contract (reference implementation)

The host keeps visible panes correct across plugin instances, panes, and mounted contexts.

**Logical context identity:**
- Cache and watch sharing are keyed by `pluginId + normalized instanceContext`, not by raw `IFileSystem*`.
- Multiple live COM instances for the same logical context may coexist; the host shares cache entries and watch state across them.
- A task may outlive registration of its pane's provider pointer. Completion invalidation therefore uses the task/admission-captured logical context for source and destination mutations; pointer-only fallback after unregistering loses `instanceContext` and must not be used for task completion.

**Visible-pane correctness rules:**
- If the direct child list of a visible folder changes, the host refreshes that folder.
- If the visible current folder is deleted, renamed away, or moved outside its current subtree, the host relocates the pane to the nearest surviving ancestor in that logical context.
- If no surviving ancestor exists, the host falls back to the plugin root.

**Mounted-context rules:**
- When a mounted context resolves to a Windows backing path, local file-system rename or move retargets the instance context and preserves the internal plugin path when possible.
- If that backing item is deleted or no valid retarget exists, the host exits the mount and navigates to the nearest surviving `file:` ancestor or the default local root.

**Watch policy:**
- Watches are mandatory for visible pinned folders.
- Additional MRU watches are best-effort and require explicit host opt-in for an off-screen cache entry.
- The current reference implementation does not opt plain cache borrows into that path, so automatic watch coverage is visible-only by default.
- Off-screen cache entries may still be invalidated by routed mutations without forcing immediate UI refresh.

### 0d. IFileSystemDirectoryWatch Interface (optional interface, required for mutable built-in plugins)

Plugins MAY provide directory change notifications via `IFileSystemDirectoryWatch`, queried from the active `IFileSystem` instance.

The reference implementation uses this interface for:

- `file` and `dummy` native watch delivery
- `ftp`, `sftp`, `scp`, `imap`, and `s3` synthetic post-mutation invalidation

Read-only `7z` remains exempt from direct watch support and participates through host backing-path dependency invalidation instead.

**Contract:**
- `IFileSystemDirectoryWatchCallback` is a raw vtable interface (**NOT COM**). Do not `AddRef/Release` it and do not store it in `wil::com_ptr`.
- The `cookie` is host-owned and opaque; plugins MUST pass it back verbatim.
- Callbacks MAY be invoked on background threads and MUST stay fast.
- The reference host may process a notification batch synchronously in callback order so rename old/new pairs remain coherent; plugins SHOULD NOT assume the host adds another asynchronous reordering stage after callback delivery.
- `WatchDirectory` watches one directory and is non-recursive.
- `UnwatchDirectory` MUST guarantee no further callbacks for that watched path after it returns, including in-flight delivery for that registration.
- Plugins MUST set `notification->sizeBytes = sizeof(FileSystemDirectoryChangeNotification)` before invoking the callback; hosts MUST validate it before reading fields.
- `overflow = TRUE` means incremental changes are not trustworthy and the host SHOULD perform a full resync of the watched folder.
- Notifications may come from real backend watches or synthetic plugin-generated invalidations.
- Synthetic v1 scope: plugins MUST emit notifications for successful RedSalamander/plugin-initiated mutations that affect watched visible folders. They do not need to poll for unrelated backend-side changes in v1.

```cpp
enum FileSystemDirectoryChangeAction : uint32_t {
    FILESYSTEM_DIR_CHANGE_UNKNOWN = 0,
    FILESYSTEM_DIR_CHANGE_ADDED,
    FILESYSTEM_DIR_CHANGE_REMOVED,
    FILESYSTEM_DIR_CHANGE_MODIFIED,
    FILESYSTEM_DIR_CHANGE_RENAMED_OLD_NAME,
    FILESYSTEM_DIR_CHANGE_RENAMED_NEW_NAME,
};

struct FileSystemDirectoryChange {
    FileSystemDirectoryChangeAction action;
    const wchar_t* relativePath;      // not required to be NUL-terminated
    unsigned long relativePathSize;   // bytes (not chars)
};

struct FileSystemDirectoryChangeNotification {
    uint32_t sizeBytes;               // sizeof(FileSystemDirectoryChangeNotification)
    const wchar_t* watchedPath;       // NUL-terminated
    unsigned long watchedPathSize;    // bytes (not chars)
    const FileSystemDirectoryChange* changes;
    unsigned long changeCount;
    BOOL overflow;                    // TRUE if changes were dropped/coalesced
};

interface __declspec(novtable) IFileSystemDirectoryWatchCallback {
    virtual HRESULT STDMETHODCALLTYPE FileSystemDirectoryChanged(
        const FileSystemDirectoryChangeNotification* notification,
        void* cookie) noexcept = 0;
};

interface __declspec(uuid("d00f72a2-faf2-47c4-abbe-85dab1e67132")) __declspec(novtable) IFileSystemDirectoryWatch : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE WatchDirectory(
        const wchar_t* path,
        IFileSystemDirectoryWatchCallback* callback,
        void* cookie) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE UnwatchDirectory(const wchar_t* path) noexcept = 0;
};
```

### 1. INavigationMenu Interface (optional)

**UUID:** `{a7c7d693-5ba9-4f4d-8e90-0a2d9d7e49e4}`

Plugins MAY implement `INavigationMenu` and expose it via `QueryInterface` on the `IFileSystem` instance.
The host uses this interface to populate the main NavigationView dropdown menu with **raw menu entries**.

```cpp
enum NavigationMenuItemFlags : uint32_t
{
    NAV_MENU_ITEM_FLAG_NONE = 0,
    NAV_MENU_ITEM_FLAG_SEPARATOR = 0x1,
    NAV_MENU_ITEM_FLAG_DISABLED = 0x2,
    NAV_MENU_ITEM_FLAG_HEADER = 0x4,
} NavigationMenuItemFlags;

struct NavigationMenuItem
{
    NavigationMenuItemFlags flags;
    const wchar_t* label;     // Display label (UTF-16). nullptr/empty for separators.
    const wchar_t* path;      // Navigation target (UTF-16). nullptr when not applicable.
    const wchar_t* iconPath;  // Optional icon path for shell icon lookup (UTF-16).
    unsigned int commandId;   // Optional command identifier; 0 when not applicable.
};

interface __declspec(uuid("a7c7d693-5ba9-4f4d-8e90-0a2d9d7e49e4"))
         __declspec(novtable)
         INavigationMenu : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE GetMenuItems(
        const NavigationMenuItem** items,
        unsigned int* count
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE ExecuteMenuCommand(
        unsigned int commandId
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE SetCallback(
        INavigationMenuCallback* callback,
        void* cookie
    ) noexcept = 0;
};
```

### 1a. INavigationMenuCallback (optional)

```cpp
// Host callback for plugin-driven navigation requests.
// Notes:
// - This is NOT a COM interface (no IUnknown inheritance); lifetime is managed by the host.
// - The cookie is provided by the host at registration time and must be passed back verbatim by the plugin.
interface __declspec(novtable) INavigationMenuCallback
{
    virtual HRESULT STDMETHODCALLTYPE NavigationMenuRequestNavigate(
        const wchar_t* path,
        void* cookie
    ) noexcept = 0;
};
```

**Callback behavior:**
- The host calls `SetCallback(hostCallback, cookie)` when `INavigationMenu` is available.
- The host calls `SetCallback(nullptr, nullptr)` when switching/unloading the active file system.
- `SetCallback(nullptr, nullptr)` is the synchronous drain point for this registration-style callback: after it returns, the plugin must not invoke the previous callback again.
- Any queued or background work that could still try to navigate must either complete before `SetCallback(nullptr, nullptr)` returns or self-drop as stale before invoking the callback.
- Plugins can call `NavigationMenuRequestNavigate(path, cookie)` (typically from `ExecuteMenuCommand`) to request navigation.
- `path` is a **plugin path** for the active file system (no `<shortId>:` prefix).
- The plugin MUST pass back the `cookie` it received in `SetCallback` unchanged.
- The plugin MUST NOT call the callback after the host clears it via `SetCallback(nullptr, nullptr)`.
- Implementations with queued callback delivery SHOULD use `RegistrationCallbackState<T>` for the common
  generation/snapshot/in-flight/drain envelope. Callback invocation remains outside the state lock, and a
  successful `TryEnter(...)` MUST be paired with `FinishInvoke()` on every return path. Provider-specific task
  accounting, cancellation, and navigation policy remain outside this helper.

**NavigationView behavior:**
- Order is preserved exactly as provided by the plugin.
- `NAV_MENU_ITEM_FLAG_SEPARATOR` inserts a separator (label/path ignored).
- `NAV_MENU_ITEM_FLAG_HEADER` renders a disabled header row.
- `path` is interpreted as a **plugin path** for the active `IFileSystem` (no `<shortId>:` prefix and no `<instanceContext>|` mount prefix).
  - For `file`, the host uses Windows absolute paths (e.g., `C:\...`).
  - For non-`file`, plugin paths are rooted at `/` and use `/` separators.
  - For non-`file`, the host persists “canonical locations” in history/settings as:
    - `<shortId>:<pluginPath>`
    - `<shortId>:<instanceContext>|<pluginPath>` when a mount context is configured via `IFileSystemInitialize::Initialize`
  - NavigationView breadcrumb/full-path display hides `<shortId>` and `<instanceContext>` and renders only the plugin path (starting at `/`).
  - NavigationView edit mode shows `<shortId>:<pluginPath>` (mount context not shown).
- If both `path` and `commandId` are provided, navigation takes precedence.
- If `path` is empty and `commandId != 0`, the host calls `ExecuteMenuCommand(commandId)`.
- The host assigns temporary Win32 menu item IDs for actionable rows (a reserved internal range in `NavigationView`); `commandId` is plugin-defined and is not treated as a Win32 `WM_COMMAND` identifier.
- When the active file system is not the built-in `file` plugin, the host adds a `Common Folders` submenu to the main NavigationView menu. Its children mirror the built-in `file` plugin's leading known-folder entries (Desktop, Documents, Downloads, Pictures, Music, Videos, OneDrive when available), preserve the same stock icons, and navigate by Windows absolute path so the pane switches to `file`.
- Plugins SHOULD keep `commandId` values stable and unique within the returned list for predictable command routing/debugging.
- If `iconPath` is provided, the host uses `IconCache::QuerySysIconIndexForPath(iconPath, ...)`.
  If `iconPath` is empty and `path` is provided, the host uses `path` to resolve the icon.

**Ownership / lifetime:**
- The plugin owns the returned array and strings; they remain valid until the next call to the same method or until the COM object is released.

### 2. IDriveInfo Interface (optional)

**UUID:** `{b612a5d1-7e55-4e08-a3da-8d0d9f5d0f31}`

Plugins MAY implement `IDriveInfo` and expose it via `QueryInterface` on the `IFileSystem` instance.
The host uses this interface to populate the disk information section and menu in NavigationView.

```cpp
typedef enum DriveInfoFlags
{
    DRIVE_INFO_FLAG_NONE = 0,
    DRIVE_INFO_FLAG_HAS_DISPLAY_NAME = 0x1,
    DRIVE_INFO_FLAG_HAS_VOLUME_LABEL = 0x2,
    DRIVE_INFO_FLAG_HAS_FILE_SYSTEM = 0x4,
    DRIVE_INFO_FLAG_HAS_TOTAL_BYTES = 0x8,
    DRIVE_INFO_FLAG_HAS_FREE_BYTES = 0x10,
    DRIVE_INFO_FLAG_HAS_USED_BYTES = 0x20,
} DriveInfoFlags;

typedef struct DriveInfo
{
    DriveInfoFlags flags;
    const wchar_t* displayName; // Header text (e.g., "C:\\" or "s3://bucket").
    const wchar_t* volumeLabel; // Optional volume label.
    const wchar_t* fileSystem;  // Optional file system name.
    uint64_t totalBytes;
    uint64_t freeBytes;
    uint64_t usedBytes;
} DriveInfo;

interface __declspec(uuid("b612a5d1-7e55-4e08-a3da-8d0d9f5d0f31"))
         __declspec(novtable)
         IDriveInfo : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE GetDriveInfo(
        const wchar_t* path,
        DriveInfo* info
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE GetDriveMenuItems(
        const wchar_t* path,
        const NavigationMenuItem** items,
        unsigned int* count
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE ExecuteDriveMenuCommand(
        unsigned int commandId,
        const wchar_t* path
    ) noexcept = 0;
};
```

**NavigationView behavior:**
- If `GetDriveInfo` fails or returns `S_FALSE`, the disk info section shows empty text + grey progress bar.
- `displayName` controls the disk info header text; if absent, the host falls back to the path root.
- The host formats labels using resource format strings (see `IDS_FMT_DISK_*`).
- `usedBytes` is preferred when provided; otherwise the host computes `total - free`.
- `GetDriveMenuItems` entries are appended under disk info using the same rendering rules as `INavigationMenu`.
- The host passes a **plugin path** to `GetDriveInfo` / `GetDriveMenuItems` / `ExecuteDriveMenuCommand`:
  - For non-`file` plugins, the host strips the `<shortId>:` display prefix before calling.
  - For `file`, the host passes a Windows absolute path.

**Ownership / lifetime:**
- The plugin owns `displayName`/`volumeLabel`/`fileSystem` strings and the returned menu array, valid until the next call to the same method or until the COM object is released.

### 3. IFileSystem Interface

**UUID:** `{12519afa-30e7-4e3a-9db2-7990c4be9a21}`

The primary interface for directory enumeration and file operations. This supersedes the original enumeration-only `IFileSystem` (`{fd57f938-3def-43d1-ba8f-2d27adf4fd56}`). Search remains an optional interface (`IFileSystemSearch`).

```cpp
interface __declspec(uuid("9be5ee85-f247-4a95-953b-5f18ed76719d"))
         __declspec(novtable)
         IFileSystemPathCapabilities2 : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE GetPathCapabilities(
        const wchar_t* path,
        FileSystemOperation operation,
        const char** jsonUtf8
    ) noexcept = 0;
};

// Separate from IFileSystem so its existing IID and vtable do not change.
interface __declspec(uuid("1e924d87-2e62-4ab4-9f37-c565d465f25e"))
         __declspec(novtable)
         IFileSystemRouteCapabilities : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE GetRouteFacts(...) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE IsTransferPeerAllowed(...) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE ValidateChildName(...) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE GetChildNameCollisionKey(...) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE JoinPath(...) noexcept = 0;
};

interface __declspec(uuid("12519afa-30e7-4e3a-9db2-7990c4be9a21"))
         __declspec(novtable)
         IFileSystem : public IFileSystemPathCapabilities2
{
    // Reads complete directory listing in a single call
    // Parameters:
    //   path: Directory path (null-terminated wide string, e.g., L"C:\\Users")
    //   ppFilesInformation: [out] Interface to access directory entries
    // Returns:
    //   S_OK: Success, ppFilesInformation contains valid interface
    //   E_POINTER: Null output pointer
    //   E_INVALIDARG: Invalid path (null or empty)
    //   E_OUTOFMEMORY: Allocation failed
    //   HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND/ERROR_PATH_NOT_FOUND): Directory doesn't exist
    //   HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED): Permission denied
    //   HRESULT_FROM_WIN32(ERROR_INSUFFICIENT_BUFFER): Directory too large for plugin limits
    virtual HRESULT STDMETHODCALLTYPE ReadDirectoryInfo(
        const wchar_t* path,
        IFilesInformation** ppFilesInformation
    ) noexcept = 0;

    // File operations (see "File Operations" section for types, flags, and callback contracts).
    virtual HRESULT STDMETHODCALLTYPE CopyItem(
        const wchar_t* sourcePath,
        const wchar_t* destinationPath,
        FileSystemFlags flags,
        const FileSystemOptions* options = nullptr, // default: unlimited
        IFileSystemCallback* callback = nullptr,    // default: no callbacks
        void* cookie = nullptr                      // default: none
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE MoveItem(
        const wchar_t* sourcePath,
        const wchar_t* destinationPath,
        FileSystemFlags flags,
        const FileSystemOptions* options = nullptr, // default: unlimited
        IFileSystemCallback* callback = nullptr,    // default: no callbacks
        void* cookie = nullptr                      // default: none
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE DeleteItem(
        const wchar_t* path,
        FileSystemFlags flags,
        const FileSystemOptions* options = nullptr, // default: no bandwidth limit
        IFileSystemCallback* callback = nullptr,    // default: no callbacks
        void* cookie = nullptr                      // default: none
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE RenameItem(
        const wchar_t* sourcePath,
        const wchar_t* destinationPath,
        FileSystemFlags flags,
        const FileSystemOptions* options = nullptr, // default: no bandwidth limit
        IFileSystemCallback* callback = nullptr,    // default: no callbacks
        void* cookie = nullptr                      // default: none
    ) noexcept = 0;

    // Batch operations (order preserved).
    virtual HRESULT STDMETHODCALLTYPE CopyItems(
        const wchar_t* const* sourcePaths,
        unsigned long count,
        const wchar_t* destinationFolder,
        FileSystemFlags flags,
        const FileSystemOptions* options = nullptr, // default: unlimited
        IFileSystemCallback* callback = nullptr,    // default: no callbacks
        void* cookie = nullptr                      // default: none
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE MoveItems(
        const wchar_t* const* sourcePaths,
        unsigned long count,
        const wchar_t* destinationFolder,
        FileSystemFlags flags,
        const FileSystemOptions* options = nullptr, // default: unlimited
        IFileSystemCallback* callback = nullptr,    // default: no callbacks
        void* cookie = nullptr                      // default: none
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE DeleteItems(
        const wchar_t* const* paths,
        unsigned long count,
        FileSystemFlags flags,
        const FileSystemOptions* options = nullptr, // default: no bandwidth limit
        IFileSystemCallback* callback = nullptr,    // default: no callbacks
        void* cookie = nullptr                      // default: none
    ) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE RenameItems(
        const FileSystemRenamePair* items,
        unsigned long count,
        FileSystemFlags flags,
        const FileSystemOptions* options = nullptr, // default: no bandwidth limit
        IFileSystemCallback* callback = nullptr,    // default: no callbacks
        void* cookie = nullptr                      // default: none
    ) noexcept = 0;

    // Transfer hints for cross-filesystem bridge buffering and progress cadence.
    // Parameters:
    //   path: Plugin-native path for the source or destination endpoint
    //   operationType: Top-level file operation (currently copy/move)
    //   endpoint: Whether the host is reading from the source side or writing to the destination side
    //   hints: [in/out] Caller-initialized struct (`sizeBytes` must be set before call)
    // Returns:
    //   S_OK: Hints populated
    //   E_POINTER: Null required pointer
    //   E_INVALIDARG: Invalid path, unsupported endpoint, or invalid sizeBytes
    //   HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED): Plugin has no meaningful transfer hints for this path
    virtual HRESULT STDMETHODCALLTYPE GetTransferHints(
        const wchar_t* path,
        FileSystemOperation operationType,
        FileSystemTransferEndpoint endpoint,
        FileSystemTransferHints* hints
    ) noexcept = 0;

    // Storage classification used by host-side auto-concurrency and diagnostics.
    // Parameters:
    //   path: Plugin-native path whose backing storage is being classified
    //   characteristics: [in/out] Caller-initialized struct (`sizeBytes` must be set before call)
    // Returns:
    //   S_OK: Characteristics populated
    //   E_POINTER: Null required pointer
    //   E_INVALIDARG: Invalid path or invalid sizeBytes
    //   HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED): Plugin cannot classify this path
    virtual HRESULT STDMETHODCALLTYPE GetStorageCharacteristics(
        const wchar_t* path,
        FileSystemStorageCharacteristics* characteristics
    ) noexcept = 0;
};
```

**Design Notes:**
- Single-call enumeration model (all entries returned at once)
- No incremental/streaming API (entire directory loaded into memory)
- Suitable for typical user directories (thousands of files)
- The public ABI has no paged enumeration contract. Any pagination proposal is owned by `Specs/Plans/WIP/Operation_Atlas_RemainingSpecificationDecisions_2026-08-04.md`; providers and hosts must not invent incompatible private paging semantics.
- `GetTransferHints(...)` is a host-tuning contract only; plugins MUST NOT treat it as a user-visible policy surface.
- `GetStorageCharacteristics(...)` is the authoritative plugin-to-host classification for Auto concurrency and diagnostics; the host does not infer storage behavior from plugin type.

### 3a. IFileSystemCancellableDirectoryEnumeration Interface (optional)

**UUID:** `{32f1b16a-fb45-4e59-98ca-61e16445c527}`

Providers whose single-call enumeration can perform substantial local work MAY implement
`IFileSystemCancellableDirectoryEnumeration`. The host queries it when the calling worker has a stop token and
falls back to `IFileSystem::ReadDirectoryInfo()` for providers that do not implement it.

The `IFileSystemDirectoryEnumerationCallback` is a synchronous per-call observer. A provider MUST NOT retain or
invoke it after `ReadDirectoryInfoCancellable()` returns. It reports scanned/total entries where known and polls
for cancellation at bounded intervals. A failed progress callback or a true cancellation result stops work
promptly, returns `HRESULT_FROM_WIN32(ERROR_CANCELLED)`, and publishes no partial directory buffer.

FileSystem7z applies this contract while waiting for another index builder, opening the archive, scanning entries,
constructing/sorting the index, and running injected delays. Mount/configuration changes increment a generation;
stale builders cannot publish. The provider caps the index at 1,000,000 items and 128 MiB of retained key text,
does not cache cancellation as a permanent failure, and securely clears password copies owned by index/open/read
sessions. FolderView already performs enumeration on its background worker, so no second plugin-owned worker is
created solely for this interface.

**Transfer/storage-hint contract notes:**
- `path` is always interpreted in the plugin's own path space.
- The host calls `GetTransferHints(...)` separately for the source side with `FILESYSTEM_TRANSFER_SOURCE_READ` and for the destination side with `FILESYSTEM_TRANSFER_DESTINATION_WRITE`.
- For any struct with `sizeBytes`, the caller MUST initialize `sizeBytes = sizeof(...)` before the call, and the callee MUST validate it before reading or writing other fields.
- Plugins with non-volume-backed storage (cloud, virtual, memory) MUST still return a meaningful classification instead of a Win32-volume approximation when they support these calls.

### 4. IFileSystemIO Interface

**UUID:** `{2c7c32b3-8a0f-4e25-8d3a-6a5f1d0a1e2c}`

Optional (but currently required by the host) I/O interface for:
- fast attribute queries (without doing a full `ReadDirectoryInfo()` enumeration)
- opening a read-only stream for file contents (`IFileReader`); a reader created through
  `IFileSystemIO::CreateFileReader` receives no options, so a provider whose transfer can block
  implements the optional `IFileReaderOperationControl` (`SetOperationControl`) and the host hands
  it the task's operation control before the first `Read` (R0f-Curl-OR1)
- propagating basic metadata (timestamps + attributes) across filesystems (`GetFileBasicInformation` / `SetFileBasicInformation`)
- retrieving item properties for a themed Properties dialog (see `GetItemProperties`)

The host obtains this interface via `QueryInterface` on the active `IFileSystem` instance.

```cpp
struct FileSystemBasicInformation
{
    uint32_t sizeBytes; // sizeof(FileSystemBasicInformation)

    __int64 creationTime;     // FILETIME ticks (100ns intervals since 1601-01-01 UTC)
    __int64 lastAccessTime;   // FILETIME ticks
    __int64 lastWriteTime;    // FILETIME ticks
    unsigned long attributes; // FILE_ATTRIBUTE_* flags
};

interface __declspec(uuid("2c7c32b3-8a0f-4e25-8d3a-6a5f1d0a1e2c"))
         __declspec(novtable)
         IFileSystemIO : public IUnknown
{
    // On success, fileAttributes receives FILE_ATTRIBUTE_* flags (e.g. FILE_ATTRIBUTE_DIRECTORY).
    // Returns HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND/ERROR_PATH_NOT_FOUND) when the item does not exist.
    // `path` is a filesystem-internal path (not necessarily a Win32 path).
    virtual HRESULT STDMETHODCALLTYPE GetAttributes(
        const wchar_t* path,
        unsigned long* fileAttributes
    ) noexcept = 0;

    // Creates a read-only file reader for `path`.
    // `path` is a filesystem-internal path (not necessarily a Win32 path).
    virtual HRESULT STDMETHODCALLTYPE CreateFileReader(
        const wchar_t* path,
        IFileReader** reader
    ) noexcept = 0;

    // Creates a file writer for `path`.
    // Default behavior: fail if the destination already exists.
    // Flags:
    // - FILESYSTEM_FLAG_ALLOW_OVERWRITE: replace existing file.
    // - FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY: allow replacing read-only targets (filesystem-defined behavior).
     virtual HRESULT STDMETHODCALLTYPE CreateFileWriter(
         const wchar_t* path,
         FileSystemFlags flags,
         IFileWriter** writer
     ) noexcept = 0;

     // Basic metadata (best-effort; may return E_NOTIMPL / HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)).
     virtual HRESULT STDMETHODCALLTYPE GetFileBasicInformation(
         const wchar_t* path,
         FileSystemBasicInformation* info
     ) noexcept = 0;

     virtual HRESULT STDMETHODCALLTYPE SetFileBasicInformation(
         const wchar_t* path,
         const FileSystemBasicInformation* info
     ) noexcept = 0;

     // Returns a UTF-8 JSON/JSON5 string describing properties for a single item.
     // The string pointer is owned by the plugin and remains valid until the next call or object release.
     // Implementations SHOULD return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) when unsupported.
     virtual HRESULT STDMETHODCALLTYPE GetItemProperties(
         const wchar_t* path,
        const char** jsonUtf8
    ) noexcept = 0;
};
```

`FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY` authorizes replacement of a read-only destination; it has no
standalone meaning without `FILESYSTEM_FLAG_ALLOW_OVERWRITE`. A writer MUST reject that contradictory flag set
with `E_INVALIDARG` before opening or changing the destination. In particular, a failed `CREATE_NEW` path must never clear a
pre-existing file's read-only attribute in order to retry the same non-overwrite operation.

### Stream and Provider Data-Integrity Contracts

- `IFileReader::GetSize()` returning `S_OK` is a size commitment, including when
  the committed size is zero. Readers that know the logical file length MUST
  validate the actual stream terminator and reject both a premature EOF and any
  bytes beyond the commitment; these conditions surface as
  `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)`,
  `HRESULT_FROM_WIN32(ERROR_HANDLE_EOF)`,
  `HRESULT_FROM_WIN32(ERROR_INVALID_DATA)`, or a more specific failed HRESULT,
  never as a successful short/overlong transfer. A zero-size commitment still
  requires validation that the provider delivered no bytes.
- A seeked known-size reader commits to the remaining range, not the original
  full range. It MUST reject an offset beyond the commitment, validate a seek to
  the committed end as a zero-byte range, and expose successful EOF only after
  the active generation terminates with the exact remaining byte count. After a
  failed generation, seek/restart MUST discard its buffered bytes and terminal
  state before a new generation can become visible.
- When a provider has both directory-listing metadata and a targeted file-size
  primitive, provider-native transfer and direct-reader creation MUST resolve
  one per-file commitment. A successful targeted result supersedes the listing;
  only an explicit unsupported/unavailable result may fall back to the listing
  or an unknown-size policy. Authentication, disappearance, cancellation, and
  hard protocol/transport errors MUST propagate and MUST NOT be converted into
  unknown size or hidden behind possibly stale listing metadata.
- Curl metadata-only size probes MUST own both body and header output callbacks
  on every attempt, including after easy-handle reset. FTP NOBODY may emit
  synthesized headers through the body callback; use a constant-storage sink,
  never the process's default CRT stream or an unbounded response accumulator.
  The sink does not turn a failed probe into success or replace the targeted
  size/reply checks above.
- Native FTP/SFTP/SCP entry lookup MUST use the shared bounded strict listing
  cursor, including single/bulk mutation admission and directory-size root lookup.
  Retain only the current row and requested match, not whole parent directories.
  A match or missing result is accepted only after successful LIST termination;
  malformed, out-of-parent, oversized rows and duplicate matches invalidate it.
  No partial match is returned on failure. Unrelated rows may omit timestamp
  materialization, but the requested occupant retains the exact ordinary parser
  metadata used by replacement validation. This is a current path observation,
  not immutable object identity or protection against a subsequent remote writer.
  IMAP retains its separate mailbox/UID adapter and is not qualified by this rule.
  Unix/DOS row parsing may reuse only filename allocation, never previous-row
  metadata: reset attributes, known size and every timestamp before materializing
  a new row. Reuse the shared strict UTF converter; invalid input must not preserve
  stale output. DOS file sizes must consume their complete integer token, rejecting
  suffixes/fractions instead of admitting a truncated numeric prefix.
- Curl cursor multi connection caches travel with the existing exclusively
  borrowed easy-handle pool entries. Detach the easy handle on success, failure
  and cancellation, and reset per-call callbacks before returning it. Repeated
  lookups must reuse healthy connections rather than destroy/recreate a pool per
  entry. The existing four idle entries per connection and 60-second lazy expiry
  apply to the paired owners; shutdown drains them outside the pool lock.
  Each entry owns distinct blocking and cursor easy handles so attaching a cursor
  cannot destroy the blocking API's private connection cache. Reset both handles'
  callbacks on return. This adds a bounded handle per entry, not another global
  pool, and does not increase the four-entry idle limit.
  A native cursor reads ahead only into its existing fixed buffer, pausing before
  accepting any callback bytes that do not fit. Small listings reach successful
  protocol termination before yielding their first row. On transport completion
  (or terminal cursor failure/cancellation), detach and return the borrow while
  the cursor retains only its buffered records and parse state; parent objects
  must not pin completed connections while child traversal runs. The worker
  clears borrowed callback state before pool publication. Large listings remain
  bounded and streaming; fragment boundaries must not drop or replay bytes.
- Providers that read object-store or HTTP-like ranged bodies MUST validate the expected byte count against both protocol metadata (for example `Content-Length` when present) and the body bytes delivered. Negative lengths, overlong bodies, and short bodies are provider data errors and MUST fail the read.
- An object-store reader MAY recover from a metadata/HEAD access denial when ranged GET remains authorized. In that case it MUST leave size unknown until a successful range response, parse and validate the response `Content-Range` total and requested start/end, capture the response revision (`versionId` or ETag), and make `GetSize()` and reads fail if those proofs are absent or inconsistent. The S3 provider follows this path only for access denial; missing-object and other HEAD failures remain fatal.
- Staged remote writers/uploads MUST treat `Commit()` as successful only after the staged object/file has been durably completed and the provider can prove the committed size matches the source size when the source size is known. Failed or mismatched staged uploads should clean up the staged object and return `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)`.
- Provider-native Copy MAY continue with an unknown source size only when it
  retains the source and can independently prove the exact complete staged and
  published byte count. Provider-native Move MUST preserve the source and fail
  before destination mutation when it cannot establish the source commitment
  required to prove completeness. A recursive destructive Move MUST complete
  that per-file commitment preflight for the whole source tree before its first
  destination mutation unless it maintains an equivalent complete rollback
  transaction.
- Archive providers MUST normalize archive entry keys to relative provider paths before indexing. Absolute/UNC/device-style keys, drive-qualified keys, empty path components, `.`/`..` components, NUL components, and stream/ADS-like colon components remain invalid archive data. Duplicate normalized keys and file/directory hierarchy collisions MUST resolve deterministically without exposing two objects at one path. FileSystem7z keeps the first indexed entry, warns and drops later duplicates, and drops a descendant when a first-indexed ancestor is a file; unaffected root entries remain browsable instead of rejecting the entire archive.
- FileSystem7z's typed route and diagnostic name contracts MUST both advertise `/` and `\` as accepted separators, matching `NormalizeInternalPath`; `/` remains preferred and component comparison remains case-sensitive. This includes mixed paths produced by Windows FolderView joins (`/folder\file.ext`). Parent, leaf, relative-path and collision-key derivation MUST agree with reader lookup. Accepting either separator in a provider path does not allow either separator inside one proposed child name, nor relax archive-entry safety rules. Export to a local or UNC folder validates only the selected source leaf against the destination provider's child-name contract before joining or writing.
- Providers whose current paths are not stable item identities (`pathTextStableIdentity = false`) MUST keep same-provider destructive or overwrite-capable mutations fail-closed unless the operation API carries and revalidates stable provider IDs.

### 4a. IFileWriter Interface (optional)

**UUID:** `{b6f0a9e1-8c8b-4b72-9f3e-2f2b4b8b9c41}`

Optional write-only stream abstraction for filesystem plugins.

The host uses this interface for **cross-filesystem copy/move bridging** (streaming `IFileReader` → `IFileWriter`) and for other host-managed data transfers.

A returned writer is an independently owned COM object. It MUST retain every provider instance, connection
service, and module lifetime it can dereference through `Write`, `Commit`, optional capability methods, or
destruction; callers may release the factory and filesystem interfaces immediately after writer creation. Curl's
public writers therefore hold a normal strong `wil::com_ptr<FileSystemCurl>`, not a raw back pointer or a module
pin standing in for instance ownership. Curl does not expose a streaming-to-final-path writer:
`CreateFileWriter` returns a temp-staged `TempFileWriter` that publishes through `PublishCurlWriterTransaction`.
`GetPathCapabilities` is built dynamically (write true for FTP/SFTP/SCP, false for IMAP) and MUST stay honest.

Notes:
- Implementations MUST be safe for large files (64-bit offsets/sizes).
- Implementations SHOULD support sequential writes efficiently.
- Implementations MUST tolerate being released without `Commit()` (treat as abort/best-effort cleanup).
- Curl FTP/SFTP/SCP writers publish through an operation-owned remote staging sibling.
  A failed upload, exact-size verification, prepare, or promotion retains its primary
  HRESULT; a failure to delete that safe staging sibling is reported separately as
  cleanup debt. A committed overwrite with a retained rollback sibling still returns
  `S_OK`, exposes the committed size, and sends the normal destination notification.
  Its first `Commit()` emits at most one aggregate content-free cleanup-debt warning;
  repeating a successful `Commit()` is idempotent and emits no second endpoint work,
  notification, warning, or alert.

`IFileSystemAtomicWriter` is an optional claim about the concrete final-path writer. The host calls
`SupportsAtomicWriterCommit(path, flags, &supported)` with the same path and effective overwrite/
read-only grants it will pass to `CreateFileWriter`. `TRUE` is valid only when readers cannot observe
partial content and `Commit()` atomically publishes the complete object at that final path. A probe,
provider name, or a writer-local byte count is not a substitute for this guarantee. When this claim
is absent, false, or fails, the bridge requires `IFileSystemObjectBinding::CreateExclusiveWriter`
and publishes through the returned exact stage authority; it never falls back to an unowned temp
pathname. FileSystemDummy implements the atomic-final route because its writer buffers privately
and commits one complete node while holding the provider mutex.

For a conflict question the host may instead pass the exact `FileSystemBasicInformationWithSize`
record to `GetFileBasicInformation`. The basic prefix covers the whole request in `sizeBytes`.
Initialize `logicalSizeBytes` to `UINT64_MAX` (unknown). A supporting provider supplies a
known regular-file size, including zero, from the same observation as the date. S3, Google
Drive and Microsoft Drive support this request. A strict prefix-only provider can reject
the record with `E_INVALIDARG` before I/O, then receive the basic prefix. Never open a
reader or request file contents to fill this field. Do not send this display record to a
writer. It carries no authority for a mutation.

For a conditional overwrite, the host requests the [replacement observation](../../Common/PlugInterfaces/FileSystemWriterReplacement.h)
when reading the destination before the decision. Its first member is `FileSystemBasicInformation`.
The leading size covers the full allocation. An exact-prefix provider can reject that size
with `E_INVALIDARG` and receive the basic request. Other observation failures grant no replacement.
A supporting provider returns its opaque object and revision bytes with the same metadata read.
The combined limit is 4 KiB. Missing required facts or overflow prevent approval. Keep the
observation for this item only and pass its original prefix to `IFileWriterExpectedReplacement`
before writing. The provider compares both fields with its writer-open observation, then
rechecks that revision before publishing. A mismatch refuses the replacement. Discard the
observation on Skip, a different name or a fresh question. Never write these tokens to logs.
The [S3](../FileSystem/FileSystem_S3.md) contract describes the remaining same-ETag race.

`IFileSystemDirectFinalCreateWriter` is a separate optional capability for a destination that can
create a new final-path file exclusively but cannot promise atomic publication. The host queries
`SupportsDirectFinalCreate(path, flags, &supported)` with the final path and effective flags. It may
use this route only without overwrite/replace grants and when the destination has no bound-object
stage route. The writer's `Write()` must keep content private until `Commit()`; `Commit()` creates the
final name directly and may leave partial content on failure. The provider may return
`ERROR_ALREADY_EXISTS`, `ERROR_FILE_EXISTS`, or `ERROR_REVISION_MISMATCH` only when no final-path
mutation occurred; the host keeps these as ordinary conflicts. Any other failed `Commit()` is
publication Unknown and blocks automatic retry or pathname cleanup. The host does not infer this
capability from provider IDs or capability JSON.

```cpp
interface __declspec(uuid("c40c2400-9fd0-4f5c-a003-8e679120ad09"))
         __declspec(novtable)
         IFileSystemDirectFinalCreateWriter : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE SupportsDirectFinalCreate(
        const wchar_t* path, FileSystemFlags flags, BOOL* supported) noexcept = 0;
};
```

```cpp
interface __declspec(uuid("b6f0a9e1-8c8b-4b72-9f3e-2f2b4b8b9c41"))
         __declspec(novtable)
         IFileWriter : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE GetPosition(uint64_t* positionBytes) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE Write(const void* buffer, unsigned long bytesToWrite, unsigned long* bytesWritten) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE Commit() noexcept = 0;
};
```

`GetPosition()` reports the current stream cursor only. It is not proof that `Commit()` published that many bytes and MUST NOT be used as committed-object integrity evidence.

### 4b. IFileWriterCommitSizeProof Interface (optional)

**UUID:** `{f64f3fed-7262-435c-b509-c9751b6e0280}`

Optional post-Commit proof exposed by a concrete `IFileWriter` through `QueryInterface`. It lets the host avoid a redundant immediate final-path size metadata request for cross-filesystem MOVE while retaining the later destination size/hash verification that gates source deletion.

```cpp
interface __declspec(uuid("f64f3fed-7262-435c-b509-c9751b6e0280"))
         __declspec(novtable)
         IFileWriterCommitSizeProof : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE GetCommittedSize(uint64_t* sizeBytes) noexcept = 0;
};
```

Contract:

- `GetCommittedSize(nullptr)` returns `E_POINTER`.
- Before this writer's `Commit()` has succeeded, `GetCommittedSize(...)` returns `HRESULT_FROM_WIN32(ERROR_INVALID_STATE)`.
- After successful `Commit()`, `S_OK` returns the exact byte count published by that Commit. The answer comes only from writer-local state and MUST NOT perform filesystem, service, or network I/O.
- A successful staged `MoveItem` promotion preserves the proof because promotion must preserve the committed object's bytes.
- The host accepts proof only after successful `Commit()` and only when it exactly matches the independently known source size. Missing interface, failed call, or size mismatch falls back to the normal final-path size verification; provider ID and `IFileSystemAtomicWriter` are not substitutes for this capability.
- This proof removes only the immediate MOVE re-stat. It never authorizes MOVE source deletion; the host still verifies final destination size and content hash during cleanup. COPY retains its final destination reader/hash pass.

The built-in Dummy, S3 multipart, and Microsoft Drive writers implement this interface. Microsoft Drive currently disables cross-filesystem MOVE, so its implementation establishes the writer contract and future-proofs the provider while COPY continues its required final hash pass.

### 4c. IFileSystemDirectoryOperations Interface (optional)

**UUID:** `{4a8f7cf2-f81c-4278-b182-7183e6bed6f3}`

Optional directory operations interface for file systems that support creating folders and computing directory sizes.

The host obtains this interface via `QueryInterface` on the active `IFileSystem` instance.

```cpp
struct FileSystemDirectorySizeResult
{
    uint32_t sizeBytes; // sizeof(FileSystemDirectorySizeResult)

    uint64_t totalBytes;     // Total size in bytes (sum of file sizes).
    uint64_t fileCount;      // Number of files counted.
    uint64_t directoryCount; // Number of directories counted (excluding root).
    HRESULT status;                  // S_OK, HRESULT_FROM_WIN32(ERROR_CANCELLED), or first error.
};

interface __declspec(novtable) IFileSystemDirectorySizeCallback
{
    virtual HRESULT STDMETHODCALLTYPE DirectorySizeProgress(
        uint64_t scannedEntries,
        uint64_t totalBytes,
        uint64_t fileCount,
        uint64_t directoryCount,
        const wchar_t* currentPath,
        void* cookie) noexcept = 0;

    virtual HRESULT STDMETHODCALLTYPE DirectorySizeShouldCancel(
        BOOL* pCancel,
        void* cookie) noexcept = 0;
};

interface __declspec(uuid("4a8f7cf2-f81c-4278-b182-7183e6bed6f3"))
         __declspec(novtable)
         IFileSystemDirectoryOperations : public IUnknown
{
    // Creates a directory at `path`.
    // Returns HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) when the directory already exists.
    virtual HRESULT STDMETHODCALLTYPE CreateDirectory(
        const wchar_t* path
    ) noexcept = 0;

    // Compute the total size of a directory tree.
    // - path: Root directory to start from (must exist and be a directory).
    // - flags: Use FILESYSTEM_FLAG_RECURSIVE for recursive computation; otherwise only immediate children.
    // - callback: Optional progress callback (may be nullptr for synchronous completion).
    // - cookie: Opaque value passed to callback.
    // - result: [out] Output result structure (caller must set result->sizeBytes).
    // Returns: S_OK on success, HRESULT_FROM_WIN32(ERROR_CANCELLED) if cancelled via callback.
    virtual HRESULT STDMETHODCALLTYPE GetDirectorySize(
        const wchar_t* path,
        FileSystemFlags flags,
        IFileSystemDirectorySizeCallback* callback,
        void* cookie,
        FileSystemDirectorySizeResult* result
    ) noexcept = 0;
};
```

### 4d. Typed route capabilities (`IFileSystemRouteCapabilities`) (mandatory)

Provides the path- and operation-scoped executable route declaration for the
filesystem plugin. **JSON is optional diagnostics** and extensions; every shipped
provider still returns its existing non-empty capability-v2 document for tools and
search extensions, but production admission and path identity never consult it.

The typed interface supplies:
- enable/disable UI commands (rename/delete/properties, etc.)
- decide whether same-provider copy/move/delete/rename or provider Create Directory is admitted
- decide whether cross-filesystem copy/move is allowed through a directional full-ID peer query
- decide which provider-native path identity relation host-side planners must use for collision, dependency, cache-notification, and refresh decisions
- validate a child name and obtain the provider-owned joined path and collision key

Executable capabilities are returned through
`QueryInterface(IFileSystemRouteCapabilities)` followed by `GetRouteFacts(path,
operation, ...)`. The path and operation select the concrete profile; callers must
not reuse facts for another path/profile without another query. The separate
interface also owns `IsTransferPeerAllowed`, `ValidateChildName`,
`GetChildNameCollisionKey`, and `JoinPath`.

`IFileSystemPathCapabilities2::GetPathCapabilities` remains inherited and mandatory
for the current same-generation provider set because removing it would change the
existing `IFileSystem` ABI. Its UTF-8 JSON is a diagnostic mirror plus extension
surface. Missing or malformed JSON is diagnosable, but cannot change a valid typed
route; conversely, positive JSON can never compensate for missing, unsupported, or
malformed typed facts.

Normative rules:
- Every `IFileSystem` implementation MUST expose the typed IID and return a complete
  `FileSystemRouteFacts` current prefix. All enum values and `BOOL` fields are
  validated; provider/profile/root IDs and accepted separators are non-empty; every
  concurrency bound and maximum child-name length is positive; route/watchdog facts
  are internally consistent.
- Variable UTF-16 facts are copied into the caller's arena. The producer validates
  exact current record sizes and never retains caller storage. The central consumer
  uses a 4 KiB normal arena, permits one exact bounded retry, rejects more than
  64 KiB, and validates all returned pointers/lengths before copying.
- Every shipped provider also returns `S_OK` and a non-empty diagnostic UTF-8 JSON document with
  `version: 2`, a non-empty `pathProfile`, a non-empty path-scoped `rootId`, and the required `operations`, `concurrency`,
  `transfer`, `identity`, `publication`, `verification`, `links`, `metadata`, `cancellation`, `names`,
  and `directories` objects.
- Providers MUST advertise unsupported actions with `false` operation fields or empty import/export policy lists. Returning `ERROR_NOT_SUPPORTED`, `E_NOTIMPL`, an empty document, or `nullptr` for `jsonUtf8` is a contract violation.
- Each true typed operation field is a feasibility claim for that exact host route; method presence and
  diagnostic JSON are insufficient. Delete means Permanent Delete and Recycle means a
  request carrying `FILESYSTEM_FLAG_USE_RECYCLE_BIN`. The host tests and admits those bits
  independently. A provider that can recycle but cannot permanently delete advertises
  `recycle:true` and `delete:false`.
- The host MUST treat missing typed QI, a failed typed call, an arena violation,
  malformed facts, empty/mismatched full provider/profile/root identity, or an
  uncomparable path identity as unavailable or a provider contract violation. The
  affected strategy is disabled fail-closed and diagnosed once per provider instance/profile.
- Missing, malformed, unstable, or unsupported typed name identity semantics are
  unavailable or a provider contract violation. Predictive planners reject before
  mutation rather than guessing.
- For a path identity accepting backslashes, canonical parent derivation preserves the
  terminating separator of an absolute drive root, extended drive root, or structurally
  supported Win32 volume-GUID filesystem root; that root has no parent. A bare volume device spelling
  is not the directory root. This is a lexical boundary, not a grant to open a path or
  an equivalence between distinct provider roots; UNC and slash-only provider semantics
  remain governed by their existing contracts.
  Every separator in a recognized Win32 root prefix must be admitted by that identity;
  an unaccepted slash remains component text.
- The canonical composite child-name helper invokes `ValidateChildName`, `JoinPath`,
  and `GetChildNameCollisionKey` against one retained typed-route generation and
  copies every output before return. Provider Invalid preserves its exact failure;
  unsupported, missing, mismatched-parent/leaf, empty, oversized, or malformed join/key
  output fails closed. It never applies generic Windows reserved-name, separator,
  length, normalization, or case rules.
- Inline F2, Batch Rename preview/worker/execution, Change Case, and Create Directory
  are the accepted consumers. Batch and Change Case combine a typed parent path key
  with the provider collision key; Create Directory canonicalizes the one parent
  listing and all suffix candidates through the same provider method. None may use
  diagnostic JSON, provider short IDs, Local-only enumeration, or host joining as a
  fallback.
- Cross-filesystem Copy/Move planning requires both the source Export query and
  destination Import query to admit the opposite full plugin ID. A strict `FALSE`
  is a truthful supported response, not malformed data; the host MUST
  reject that direction before task creation, popup allocation, or worker start.
  Since R0f (2026-09-03) every built-in network and cloud provider (SMB/UNC through Local,
  FTP/SFTP/SCP, S3, Microsoft Drive, Google Drive) publishes the opposite full plugin ID for
  import Copy/Move and advertises its same-provider Copy/Move/Rename truthfully through the typed
  route facts; the earlier FTP/SFTP/SCP restriction (empty import lists until atomic no-replace
  publication existed) is gone, and each provider's spec owns its containment and publication
  rules.
- `FileSystemRouteFacts::cancellationRoute` is required for the exact requested path and operation and is one of
  `bounded`, `providerWatchdog`, or `uncontained`. `bounded` means the complete executable route,
  including readers/writers opened by it, has a deterministic tested quiet point.
  `providerWatchdog` means the provider owns a tested nonzero watchdog, backend-cancel,
  quarantine, and unload-safety route. `uncontained` means no in-process bound is currently
  proved. The host rejects an uncontained mutation route before allocating a task, card, or
  worker; operation booleans and import/export lists cannot override that rejection.
- `providerWatchdogTimeoutMs` is also required. It MUST be a nonzero unsigned
  32-bit value only for `providerWatchdog` and MUST be zero for `bounded` and `uncontained`.
  The value is provider-owned; it is not a host join deadline. The retired
  `quietPointTimeoutMs` member is invalid because the host never enforced it.
- Route containment does not enable browsing or inspection. An uncontained provider instance may
  still enumerate and expose non-mutating information; only File Operations mutation admission is
  disabled for that exact response.

**Path-profile rule:** typed facts are per active `IFileSystem` instance, requested path,
operation, and returned `pathProfileId`, and MAY vary based on:
- plugin mode (e.g. S3 vs S3Tables),
- transport/protocol (e.g. FTP vs IMAP within a single DLL),
- connection/profile configuration.

The host MUST NOT assume an instance or DLL has one fixed capability set.

**Namespace-root rule:** `rootId` is an opaque provider assertion identifying the namespace root
that contains the queried path. It is compared only inside the same plugin, configured instance,
and returned path profile; the host does not parse it. Multi-root instances MUST return distinct
stable IDs for distinct local volumes, buckets/directory buckets, device storages, drives, or other
provider roots. A single-root configured instance MAY return one stable provider-root token. The
value is admission qualification, not object mutation authority; exact source/destination identity
still comes from binding and boundary revalidation.

Local resolves the requested path's lexical volume root and queries that exact
mount root's current volume GUID on every route query. Canonical existing ordinary
drive paths may establish the root with fresh metadata-only handles: observe a direct
physical DOS-device mapping, open its volume root, and open the relative path with
`OBJ_DONT_REPARSE`. Both root and leaf must be non-reparse, the normalized DOS path
must match exactly, and the opened root's volume GUID must match a fresh query of
the current drive root. Both opens request only `FILE_READ_ATTRIBUTES | SYNCHRONIZE`;
the directory open must not request `FILE_TRAVERSE` or cause an oplock-break
acknowledgment wait. All handles close before returning. This path never follows
a leaf or ancestor link and does not replace mutation authority. Noncanonical,
missing, long, extended, remote, SUBST, unknown-mapping, unsupported or uncertain
observations retain the existing Win32 resolver; fresh drive-type classification
still applies on every query. A short-lived route cache
may reuse the encoded root token only when both the lexical root and freshly
observed GUID match its entry. It MUST NOT open the requested path to follow a
final reparse point: route identity follows the same lexical mount-root semantics
on cold and warm queries. If root resolution fails, return
`local-provider-root`; if the direct GUID is unavailable, use that call's
lexical root token and invalidate any retained GUID-backed entry. Route
classification does not chase SUBST aliases to their backing volume. These facts
do not replace no-follow mutation bindings or the operation-specific typed query.

#### ABI-v2 operation control and object binding

`FileSystemOptions` includes `FileSystemLinkPolicy::{Preserve, Skip}` (consumed by Copy; a Move
always receives Preserve), `FileSystemMoveMode::{Default, NativeOnly}`, an absolute
`GetTickCount64()` deadline, and an optional raw `IFileSystemOperationControl` callback plus cookie.
Follow value 0 is reserved and invalid. The callback is not COM. The host keeps it alive until the
provider call and every object opened with those options are released.

Every provider entry point that consumes a non-null `FileSystemOptions` validates the complete
header before provider I/O. Only `FILESYSTEM_LINK_PRESERVE` and `FILESYSTEM_LINK_SKIP` are valid.
The per-call link policy overrides any provider configuration default and remains fixed for the
call; a provider MUST NOT reread its live link-policy configuration while that call is executing.

The operation-control ABI is synchronous and thread-safe. It exposes:

- `FileSystemShouldAbort`, the bounded cancellation/deadline checkpoint;
- `FileSystemGetDiscoveryMode`, returning `FILESYSTEM_DISCOVERY_AHEAD` or the irreversible
  `FILESYSTEM_DISCOVERY_JUST_IN_TIME` mode selected after Skip;
- `FileSystemReportDiscoveryProgress`, accepting a size-validated
  `FileSystemDiscoveryProgress` with cumulative bytes/files/directories for that governed
  top-level provider call, current retained queue depth, and `traversalClosed`.

Recursive providers query the mode at bounded producer/consumer scheduling checkpoints. A callback
failure or invalid mode switches provider scheduling to just-in-time or fails the reporting call;
it never authorizes an unbounded queue or a second totals traversal. Reported cumulative counters
are monotonic within one callback cookie. The host may invoke the control concurrently from provider
workers, so provider and host implementations must not depend on UI-thread affinity. Enumeration
metadata is outside the byte-bandwidth budget; transfer and verification bytes remain governed by
`FileSystemOptions::bandwidthLimitBytesPerSecond`.

The cookie, not the interface pointer, identifies the discovery scope a report belongs to. A caller
that is itself the traversal owner for a selected root gives its own nested provider calls a
different `operationControlCookie`, so a provider always reports honestly for the call it was given
and can never publish its record into a scope it does not own. Providers must therefore treat the
cookie as opaque, pass back exactly the one handed to the call, and never cache or share it between
calls. `FileSystemShouldAbort` and `FileSystemGetDiscoveryMode` stay live on such a nested call: a
suppressed discovery scope never weakens cancellation, deadline or discovery-mode behavior. The
ordinary `IFileSystemCallback` cookie is a separate argument and is unaffected.

A provider that reports `traversalClosed` is asserting that its governed call fully resolved the
root it was given. When the same call can instead end without committing and hand the remaining work
back to the host, as a Native directory rename refused by an existing destination directory does,
the host may keep the reported counts and withhold that closure until it knows which traversal owns
the rest. That staging is a host decision; providers report their own truth unchanged.

One governed call is one discovery scope, whatever the shape of its selection. A bulk entry point is
given one operation-control cookie for the whole call and the caller has no way to tell one selected
root's scope from another's, so the provider adds its roots' cumulative streams together and closes
once, after the last root. Several closures in one call are a contract violation: the first would
declare the caller's totals final while later roots are still producing work. When roots run
concurrently the aggregate must be advanced and emitted under the same lock, or two workers can
deliver their snapshots out of order and hand the caller a cumulative stream that goes backwards.

Every mutation entry point closes its scope exactly once, on every exit, including error, partial
and cancellation. A scope the caller can never close is worse than one that closes on the totals the
call actually reached. Two silences are deliberate and are not this defect. A recursive directory
copy reports nothing for its root, because the walker owns the root and descendant totals. A bound
conditional delete reports its closed record for files only, because a bound directory delete
continues into a recursive removal that owns its own accounting.

Required-argument rejection and malformed option headers occur before the provider accepts a
discovery scope; in particular, malformed headers are never used to read callback fields.
For a valid singular Local Copy or Move, the provider retains one call-owned closure state from
accepted arguments through worker quiescence. A failed callback is still a closure attempt; it is
not retried as another closure. A recursive Copy may resolve a root setup conflict before discovery
is final. After a recursive call publishes its final discovery record, it never starts a new
whole-tree traversal under that cookie: a later failure retains its original result and mutation
truth. Item-level retries already owned by the walker remain available, as does a new governed call. If a
subsequent root probe observes a different object kind or directory attribute after the initial
discovery classification, Local refuses that attempt with ERROR_FILE_INVALID. This comparison is
not an object-identity pin and does not remove later filesystem races.
Discovery describes what a call had to discover, not what it moved. A Move of a directory is one
rename that relocates the whole subtree without enumerating it, so that root contributes one
directory and no descendant files or bytes, while a Copy of the same directory walks it and reports
every descendant.

Every shipped provider that mutates on a route the host calls directly, which is every profile that
advertises Copy, Move or Delete, reports discovery for that governed call through the shared
`Common::FileOperations::DiscoveryScope` (`Common/FileSystemDiscoveryScope.h`) and never assembles a
`FileSystemDiscoveryProgress` by hand. The scope is constructed from the call's own options, never
from a thread-local ambient carrier such as the Curl, S3, Google Drive and Microsoft Drive
operation-options scopes, which belong to whichever call owns the current thread; the options header
is validated before the scope reads it. The scope is hoisted to the public entry point: a helper that
a singular and a bulk entry point share runs once per selected root and may only add to it, never
close it. A singular call closes as soon as its totals are final, before the first byte moves
whenever the provider already holds the size, so the caller's card never has to guess; a bulk call
closes once, after its last root. An unknown size is reported as an item with no bytes, never as a
zero-byte file.

What each provider already holds before it mutates, and therefore reports on its direct routes:

| Provider | Copy, Move and Delete discovery record |
|---|---|
| Local | Its own aggregator (`FileSystem.FileOps.cpp`), with the two deliberate silences above. A recursive Copy's walker closes the root when its producer's listing ends, one worker included, never after the last byte (I35 S2). |
| Dummy | The node, before mutating: a leaf's exact size; a directory Copy or Delete the generated subtree, where an ungenerated child count is unknown rather than zero and discovery never forces generation; a single-item Move one directory; a bulk walk one discovery per node it visits. |
| Curl | Each listing entry on the single-threaded enumeration: a leaf's exact size where the dialect reports one and an unknown-size file where it does not; a server-side rename the object and nothing beneath it; a bulk entry point each selected root on its pre-pass, then the walk's descendants. |
| S3 | The complete transfer plan, classified before any object work: a key ending in `/` is a directory, any other key a file, and a listed prefix is one directory even when the bucket keeps no marker. A singular call closes on that total up front; a bulk call publishes every root from its existing estimate pre-pass and closes before the first transfer; a delete reports the object, or the first listing of the prefix it clears. S3 always knows a size. |
| Google Drive | The resolved leaf's `size` when the API reports one, otherwise an unknown-size file (native documents); a tree Copy the root folder and every child at the point it is popped from its frame, skipped collisions included; a native folder Move one directory; a Delete the item alone, because Drive removes a subtree as one object. |
| Microsoft Drive | The item the move's own metadata GET already describes: a leaf's exact size, a folder one directory and none of its descendants unless a merge visits them, in which case each visited or skipped child once; a Delete the item alone. No request is added for discovery. |
| MTP | The source as the backend's path cache already holds it (`IMtpBackend::GetCachedItemSummary`), reported before the device mutates by its own read-only command so that a command the watchdog abandons can never reach the caller's frame: a file's size as last listed, a directory one directory because the device relocates or copies it as one object. The live committed size stays with `GetFileSize`, which refreshes first. `FileOps.Mtp.Discovery.SourceLookupUs` records each lookup's cost and whether the cache served it. |
| 7-Zip | Exempt: every mutation entry point is `ERROR_NOT_SUPPORTED` and the profile advertises none. |

The executable witness for each provider is its `DiscoveryScope_<Provider>DirectApi` case in the FileOps
`FileOpsFamily_DiscoveryScope` family, which drives the entry points against the provider's fake
backend through a recording `IFileSystemOperationControl` and asserts that the cumulative stream
never decreases, that exactly one report closes it, that the closure is the last event and that it
closed on the exact expected totals, then runs one same-endpoint leaf transfer through the host and
requires the task to have seen a closed exact record before the transfer completed.
`Tools/Tests/TestHarnessSourceContracts.Tests.ps1` guards the source: every `Plugins/FileSystem*`
directory is either described there or exempt, every mutation entry point carries the scope or
delegates to a helper that does, and no provider calls `FileSystemReportDiscoveryProgress` itself.

The built-in Local, Curl, Microsoft Drive, MTP, and S3 providers join
`FileSystemShouldAbort` at their bounded enumeration, item-start, reader/writer, retry, commit, and
recursive scheduling boundaries even while a profile advertises `abort: false` and
`deadline: false`. Those false claims are intentional: a provider may change either claim to true
only after every blocking transport call in that profile has a bounded abort/deadline route and an
executable teardown/quiet-point test. A checkpoint between blocking calls improves cancellation
latency but is not itself evidence for a true capability bit. MTP watchdog abandonment quarantines
the affected device session; it never terminates a worker thread or unloads a plugin with live work.

The Local provider's content-capable `IFileSystemBoundObject::OpenReader` is the fixed-volume
regular-file exception with an executable pending-I/O quiet point. It reopens the already-retained
object as an independent overlapped handle, verifies the same `FILE_ID_INFO`, and keeps logical seek
position in the reader rather than in a shared kernel file pointer. While an overlapped `ReadFile`
is pending, the reader polls the captured `FileSystemOptions.operationControl`; Cancel/deadline
cancels only that `OVERLAPPED` request with `CancelIoEx`, drains completion, returns the original
control HRESULT, and reports zero bytes. Normal completion advances the private position and
`ERROR_HANDLE_EOF` is exposed as ordinary successful zero-byte EOF. The legacy Local path reader
uses the same overlapped implementation but has no operation control; File Operations must prefer
the option-bearing exact bound reader. This does not change the profile-wide `abort: false` or
`deadline: false` claims, because writer and other provider-call paths are not proved by this rule.

`NativeOnly` is valid only for Move. A provider receiving it MUST either complete its qualified
provider/OS-native Move or fail before any generic/unqualified fallback. A provider-native
conditional server-side strategy may include source deletion as an intrinsic part of that proven
route. A provider may advertise `nativeMove: true` only when this constraint is executable for the
queried path profile.

Optional `IFileSystemIdentityDelete` (`7c2d9a4e-5b31-4f8e-9a6d-0e3f1b7c8d52`, C10) lets a
provider without object binding name the object at a path with a stable identity
(`FileSystemDeleteIdentity`: an object key with its version or ETag, a provider file id):
`ResolveDeleteIdentity` is read-only and no-follow; `DeleteIfIdentity` behaves as `DeleteItem`,
including its per-item receipt, but deletes only while the live identity still equals the one
resolved earlier and returns `ERROR_REVISION_MISMATCH` with nothing deleted otherwise. S3 and Google
Drive implement it; the host pins every Permanent Delete root through it while the task prepares.
A provider with object binding may implement it only for the objects its binding reports as
unsupported (an object it opens but cannot identify): it then resolves corroboration facts (kind,
attributes, size and last-write time for a file, creation time, and the 64-bit index with the volume
serial as corroboration only; for a folder, the digest of its whole no-follow listing, its pinned
tree), returns `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)` from `ResolveDeleteIdentity` for an object it
can bind, so a delete by name never replaces exact authority, compares the facts again on the no-follow
handle that performs the delete, and deletes only the entries of the pinned tree, each after comparing
its own facts (a stop after a deletion reports the partial-tree receipt). The Local provider does this
for identity-less locations (I35 R7.3, D-7.3). The host also uses the file form for the source of a
Managed Move at such a location (I63 B7): it resolves the facts before the copy opens the file and
deletes after the destination's publication proof.

Optional `IFileSystemProtectedPublication` (`abc69090-ec9c-4bb5-989e-ab99ae03c777`) supplies a live
observation of an owned, published SMB regular file whose original stage handle still denies data
writes and deletion. Local may hold this protection when `CreateExclusiveWriter` receives
`FILESYSTEM_TRANSFER_TUNING_PROTECT_MOVE_PUBLICATION`. Local finalizes named streams and extended
attributes through the retained writable stage handle before promotion and keeps the original sharing
mode throughout finalization. The snapshot verifies the current name and returns logical size,
attributes, and creation, last-write and change times on the original handle.
If the original handle still reports the owned stage name, Local checks the final name with a
fresh no-follow read handle and matches its nonzero legacy index, volume, one-link regular-file
kind, size and last-write time to the original. The index corroborates simultaneously held handles
and confers no authority to reopen the object for mutation.
The host may use matching observations from that same retained publication for a removal-only
Managed Move Retry after a known non-commit. It still requires the source's exact revision. Losing
the bound object ends the protection.

Optional `IFileSystemGuardedRecycle` (`886ee749-06ad-430d-83a3-5107e92b47ae`) is a single-file
Local provider extension for Move's Delete source decision. `RecycleIfSourceUnchanged` borrows the
accepted regular-file object snapshot and last-write time, or the Local provider's corroboration
for a one-file decision on an identity-less route. The matching-name rule requires stable object
and revision identities at both ends. The host retains its verified destination pin while the
Recycle call runs.

After reporting the last pre-delete progress callback, the single-item Shell sink resolves the
actual `IShellItem` file-system path and rechecks the accepted source with a no-follow open.
An unavailable or changed witness refuses the operation with `ERROR_REVISION_MISMATCH` and an
explicit no-mutation receipt. The host keeps the replacement and bypasses permanent-delete
escalation. On success the comparison proves the source at the callback boundary. The Shell
performs its own subsequent mutation, so a change after callback return can still race it.

Optional `IFileSystemCopyWithMetadataConsent` (`6d5bd8b2-1418-4c38-84f3-ac4089b44150`) allows the
host to use the same typed metadata decision on an ordinary Native Local Copy. It accepts the
existing cooperative task budget when available and borrows `IFileSystemCopyMetadataConsent`
until the one selected item and all its recursive workers finish. Its loss decisions cover only known
loss of Mark of the Web, other named streams, or extended attributes. `Zone.Identifier` counts
only as Mark of the Web. `S_OK` accepts that loss for the observed file, `S_FALSE` skips the file,
and `ERROR_CANCELLED` cancels the call. The Local walker emits the regular skipped-leaf event and
continues independent siblings after a Skip. A private overwrite stage is removed before reporting
Skip or Cancel, or reports the existing uncertain cleanup outcome if retraction cannot be proved.

For Native Copy, retain [recall-on-open from directory enumeration](https://learn.microsoft.com/en-us/windows/win32/fileio/file-attribute-constants).
Use the walker's entry or an exact lookup for one selected file. Check recall-on-data-access
there and on the bound object. Request [no recall](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-createfilew)
on the initial open. If the listing indicates a download, request only metadata access.
Release the transfer permit and call `ConfirmCopyHydration` before reading content or
creating an output or stage. Only `S_OK` permits a download. Reacquire the permit,
check the name still refers to the same regular file and its size still matches,
then reopen that object for content. Without the callback, report `ERROR_FILE_OFFLINE`. A download decision
never authorizes a metadata loss, overwrite or source removal.

For an eligible Local folder merge, `DeferredCopyFiles()` may also supply a borrowed
`IFileSystemDeferredCopyFiles` sink. A null result keeps all questions inline. Only the
original walk may offer an untouched ordinary file directly inside the existing root.
`TryDeferCopyFile` may run concurrently. It receives the item cookie, both paths and
one of two proven refusals, a writable plain destination already exists or sharing
denied the source read before opening it. Release transfer permits and file handles
first. Do not offer retries, new directories, links, replacement grants, completed work,
uncertain outcomes or anything needing cleanup.

Only `TRUE` transfers that leaf. End its native attempt with a `Deferred` terminal
event and no publication, Skip, failure or completed bytes. The native walk continues.
When the list fills, one matching Skip rule may settle an accepted file without
another transfer. Count that Skip exactly once even if a later question is canceled.
After joining workers, call `FinishDeferredCopyFiles` once if any leaf was accepted.
Pass the original status, completed bytes and first unused logical leaf ID. The host
reuses that traversal's discovery and budget. It returns the combined status and
mutation facts for the handed-off work only. Merge those facts with all earlier native
publications and any cleanup still pending before reporting the item. Signal completion
of the root directory only if all its work completed. Never restart that walk.

On the direct-final route the provider queries flags on the actual destination parent before
creating the final name. If flags identify a missing capability, it checks the bound source for
the affected metadata and asks only for the proven class. On Proceed it rechecks the source
binding and metadata and confirms the destination parent identity and capabilities while keeping
the parent pinned through final-name creation. On the overwrite route a proven loss observed on
the private stage can enter the same decision before publication. Proceed rechecks the source
binding and stage facts. EFS preparation, protected content and publication verification retain
their own gates. Loss identified only after final-name creation stays in the ordinary item
receipt. The host can report it against the retained destination.

`ReportCopyMetadataConsent` sends the actual loss bits that were expressly accepted on every
affected object in the selected item. An unapproved occurrence anywhere in that item removes
its class from that report. The ordinary V3 receipt continues to report all losses. Existing
caller interfaces, call options, mutation-receipt sizes, and the behavior of Copy calls without
this optional decision interface stay compatible.

The pinned-tree scale selftest temporarily sets the actual Local provider to manual Delete concurrency 8,
verifies the typed route, and restores and verifies the original provider configuration after its workers
are quiet. It uses the canonical selftest setter so the host configuration mirror and dirty tracking follow
the mutation. Restoration compares the provider's normalized configuration and original effective budget,
then restores the exact prior host-map entry or absence and dirty flag. An unavailable canonical baseline
permits only a best-effort recovery attempt, never a verified restoration. Local witnesses cover normalized
defaults, nondefault settings and early-exit restoration. Its 2,466-entry whole, chunked and configured NAS
scenarios retain their existing identity checks. A failed worker drain or configuration
restoration fails the case.

The configured NAS branch of the identity-less 2,466-entry scale selftest has one
180-second total post-consent completion budget, multiplied once by the runner timeout
scale. Repeated question and completion waits share its monotonic deadline. Local and
chunked branches retain their existing waits; identity, cancellation, complete-deletion,
worker-drain and configuration-restoration checks are unchanged. This correctness budget
is not a throughput or performance-neutrality requirement.

Optional `IFileSystemObjectBinding`
(`d8ae290a-b84c-42ec-982c-7c01dedc7603`) and `IFileSystemBoundObject`
(`5ed3921d-a486-42cc-a5c3-33d97f75c5b5`) implement:

- no-follow `BindObject` with explicit read/metadata/delete/rename/publication flags;
- atomic `CreateExclusiveWriter` returning both writer and owned-stage token;
- atomic `CreateExclusiveDirectory` returning the exact newly created directory-stage token;
- bounded literal `ReadBoundLink` from the exact retained link object;
- `CreateExclusiveLink` returning the exact owned file-symlink, directory-symlink, or junction
  stage token;
- immutable object/revision snapshot and `IsSameObject`;
- reader/basic-information read and exact-object basic-information write through the binding;
- conditional `PublishAs`, `RenameIfUnchanged`, and `DeleteIfUnchanged`;
- `AbortOwnedObject` only for the exact exclusively created object.

On Local, metadata-only and ordinary Delete bindings request no recall and do not
request file data. Content, revision checks and the separate Move cleanup grant
retain their original requirements. The no-recall flag applies to the Local open.
It makes no guarantee about a sync service or Shell Recycle.

The host and Local classify `AbortOwnedObject` through `FileSystemClassifyOwnedStageAbort`.
Removal needs `S_OK` and an exact-size, known receipt confirming the mutation and the original's
absence. A known non-commit with the object still present means retained. Treat truncated,
contradictory or unconfirmed removal replies as unknown. Only confirmed removal clears cleanup debt.

An exact bound object may additionally expose `IFileSystemBoundMetadata`
(`145b7908-1876-4c76-9900-88961d43f2ab`). `GetMetadataSnapshot` reports a bounded per-object feature
mask and logical/allocated-size facts from the retained no-follow handle. A feature class the
provider failed to inspect is an inspection failure returned from the call, never a class reported
as unsupported: the host treats an unsupported class as absent and would prove nothing about it. `TransferMetadataTo`
accepts only another exact bound object: `PREPARE_CONTENT` applies allocation/encryption features
before bytes are written; `FINALIZE` transfers named-stream/EA/basic metadata and classifies
security. The returned attempted/preserved/lost/changed/informational masks are authoritative for the
item: `changedFeatures` is a difference the user may act on (a protected source DACL, `SE_DACL_PROTECTED`,
replaced by the destination's inheritance), `lostFeatures` a class not preserved or, for security, not
verifiable because a descriptor could not be read (with `firstFailure`), and `informationalFeatures`
a difference that is the destination's expected behavior (inherited or absent explicit ACEs, owner,
primary group). `informationalFeatures` is a sizeBytes-guarded suffix: a caller that passes
`FILESYSTEM_METADATA_TRANSFER_RESULT_LEGACY_SIZE` receives those differences, and an unverifiable
descriptor, in `changedFeatures` as before, and the provider never writes past the caller's size. Capability JSON is a path-profile summary and MUST NOT be treated as proof that a particular
object's metadata was preserved. A provider MUST NOT reopen either pathname inside this interface.
Success with invalid structure sizes, an unowned destination, or unavailable exact authority is a
contract failure, not permission for a pathname fallback.

An exact bound regular object may additionally expose `IFileSystemBoundContentProof`
(`ed24d2c9-3377-468a-a8b2-72862353f7d1`). `GetContentProof` reads only the already-bound
object/revision and returns a size-validated `FileSystemContentProof`. Phase 4 defines
`FILESYSTEM_CONTENT_PROOF_BLAKE3_256` as a 32-byte BLAKE3 digest plus the exact content size. The
provider MUST NOT reopen a pathname, follow a link target, or return a proof for a different
revision. This interface is optional and verification-only: it never authorizes overwrite, Skip,
publication, artifact cleanup, or source deletion. A missing/failed/malformed proof may fall back
only to an advertised exact bound-object host readback; otherwise the item reports verification
`Unavailable`.

A provider that implements `IFileSystemObjectBinding` may additionally expose
`IFileSystemExpectedOccupantPublication` (`7c1f5d0e-3b7a-4f0c-9a55-2e8d6b41c3f7`, I63 B2) for an
existing destination it can open and cannot identify, where `BindObject` returns
`ERROR_NOT_SUPPORTED` and `PublishAs` therefore has no exact destination to replace.
`ReadExpectedOccupant` returns a size-validated `FileSystemExpectedOccupant` (attributes, creation
and last-write time, size, and the file index or zero) only for a regular file the location cannot
identify; it returns `ERROR_NOT_SUPPORTED` for an object `BindObject` can bind, for a directory and
for a link or any other reparse point. The host keeps the structure from the user's decision to the
publication and never interprets it. `PublishOverExpectedOccupant` takes the exact owned stage,
requires `FILESYSTEM_FLAG_ALLOW_OVERWRITE` (and `FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY` for a
read-only occupant), reads the occupant again and renames the stage over the final name only while
that read equals the expectation; otherwise it fails with `ERROR_REVISION_MISMATCH` and publishes
nothing. A read-only attribute is cleared only after the facts matched and is restored when the
rename does not commit. A rename the location refuses leaves the occupant and the stage as they
were: the provider MUST NOT fall back to writing over the occupant, hold a handle on the occupant
during the transfer, or set a copy of it aside. The result structure and the returned published
object follow `PublishAs`, including `outcomeKnown`; a stage without a persistent identity whose
rename failed is reported as a known non-commit only when the stage is found again under its own
name. The interface grants nothing by itself: it is used only after a typed user decision for that
occupant. `ReadUnidentifiedMetadataFeatures` (I63 B7) reports the `FILESYSTEM_METADATA_*` classes
present on a regular file the location opens and cannot identify, read no-follow, as
`GetMetadataSnapshot` does for a bound file; it returns `ERROR_NOT_SUPPORTED` for an object
`BindObject` can bind, a directory, a link or any other reparse point, and a class it failed to
inspect is a failure of the call. The host keeps a Move source whose streams, extended attributes,
encryption or cloud placeholder its pathname copy does not carry.

Every conditional call initializes `FileSystemConditionalMutationResult::outcomeKnown`, including
transport failure. Unknown outcome forbids retry or destructive cleanup until exact reconciliation.
`expectedDestination == nullptr` means publish/rename only if absent; replacement requires the
exact bound destination. `FILESYSTEM_FLAG_ALLOW_REPLACE_LINK` is valid only together with
`FILESYSTEM_FLAG_ALLOW_OVERWRITE` and an expected destination whose no-follow snapshot is Link.
Ordinary Overwrite cannot replace a link object. Success with a required null output is a contract
violation.

The initialized known-noncommit value is not valid after a potentially committing rename, delete,
abort, publication, or replacement-rollback call unless exact retained authority proves the
original object still exists. A failed pathname operation followed by unavailable or contradictory
reconciliation reports `outcomeKnown == FALSE`; it must not inherit the pre-call default. Delete and
`AbortOwnedObject` obey the same rule as rename.

For Local bound case-only rename reconciliation, exact identity and the final leaf spelling are
both required. The committed and original spellings must be distinguishable. The Local provider's
legacy information-class fallback keeps the same held handle and conditional replacement policy.

An operation-wide `FILESYSTEM_FLAG_ALLOW_OVERWRITE` bit does not fabricate
`expectedDestination`. If the final name is absent, publication remains exclusive and returns the
new bound authority. Providers must not select a replacement-only writer or fail for a missing
destination merely because that compatibility bit is present.

`ReadBoundLink` never opens, reads, hydrates, or mutates the target object. The caller first supplies
an empty target buffer; `ERROR_INSUFFICIENT_BUFFER` returns the exact UTF-16 length, after which one
bounded retry supplies the buffer including its terminating NUL. Preserve is literal: the payload is
the stored target text with its stored relative/absolute spelling and flag, `targetMapping` is
`OutsideSourceRoot`, and the source-relative length is zero. The transform's roots and at most 4,096
component mappings are validated and otherwise ignored; `MappedInsideSourceRoot`,
`InsideSourceRootUnmappable`, and the source-relative buffer are reserved for an optional retarget
transform that no built-in provider implements. The returned string is capped at 32,767 UTF-16 code
units, and a partial/missing required buffer fails the call. `CreateExclusiveLink` must fail when
the stage name already exists and return a bound ownership token for the exact newly created link.
Success with a null token, a partial target payload, an unsupported link kind, or an unowned stage is
a provider-contract violation/failure; the host never falls back to creating target contents.

Binding is optional. Its absence disables managed destructive Move and identity-owned recovery for
that path profile; it does not disable honest Copy or a separately advertised/tested native Move.
It also disables host-owned Permanent Delete unless the provider exposes a separately advertised,
contract-tested native exact-identity delete that consumes the immutable selected identity and returns
known mutation truth. Pathname reopen after confirmation is not such a strategy.
The host copies `objectId` and `revisionId` during `GetSnapshot`; provider-owned pointers are valid
only for the bound-object lifetime and are never retained as raw authority. Revalidation rebinds
the current provider path no-follow, calls `expected->IsSameObject(current)`, and cross-checks the
copied object/revision snapshots. `IsSameObject == true` and object-ID equality must agree; a
disagreement is a provider-contract violation, while a matching object with a different revision
snapshot or kind is Changed. Missing,
unsupported, changed, indeterminate, and provider-contract-violation are distinct states. `S_OK`
with a null bound object, an invalid kind, an empty/null object ID, an inconsistent revision
pointer/length pair, or an identity token over 64 KiB fails closed as a provider-contract violation.
With `FILESYSTEM_BIND_READ_REVISION`, the host requires an immutable, nonempty
revision token for a regular file. The Local provider captures creation time,
last-write time, change time and size from the bound file. It uses a
data-readable handle for these facts and refuses the flag if the location
cannot supply a usable change time. A Local reader opened on a revision-qualified
binding excludes data writers before comparing the captured revision on the actual
read handle. A conflicting writer or a changed revision fails the open. The read
handle keeps its sharing restriction until closed. A revision-qualified Delete
uses its ordinary strict sharing mode, which protects the compared file against
data writes or replacement until mutation. The host opts into revision capture
for an individual binding.

`FILESYSTEM_BIND_MOVE_SOURCE_CLEANUP` is a top-level bind grant for the built-in Local provider.
The host uses it with `FILESYSTEM_BIND_DELETE` for the bound read-only regular original on an
explicit Move between separately qualified local volumes. It is unavailable to Recycle, Delete,
replacement, directory and link removal, and cleanup by name. The provider requests attribute
write access only on the read-only route and applies the grant to the exact no-follow handle.
After an access denial the provider may retry without attribute-write access. It can return that
binding only when the narrower handle identifies a plain regular file with the read-only bit clear.
For a file that remains read-only, the provider reports the original access denial during binding.
The host verifies publication and any requested readback, then checks the exact source and
published revisions while retaining a read pin on the destination through source disposition.
Read-only cleanup uses extended disposition. Legacy disposition may temporarily clear the
read-only attribute on the same single-link file when extended disposition is unsupported.
Access denial from extended disposition ends the attempt. If legacy disposition fails, the
provider restores the attribute through its retained handle and reports a restoration failure.
After a known non-commit, a removal retry reopens the verified destination with the same pin and
checks both revisions again. When either check or the pin fails, the source is retained.

`FILESYSTEM_BIND_RESTORE_DIRECTORY_METADATA` is a top-level bind grant for the built-in Local
provider. The caller combines it with `FILESYSTEM_BIND_NO_FOLLOW` and `FILESYSTEM_BIND_READ_METADATA`
only. This opens a plain directory with `FILE_READ_ATTRIBUTES | FILE_WRITE_ATTRIBUTES` and permits
`IFileSystemBoundObject::SetBasicInformation` on the bound handle. It grants no Delete, Rename, or
publication authority. For Bridge Copy, the host rebinds each newly created Local folder after its
children finish and compares its bound identity with the identity recorded at creation before
restoring its basic information. A missing, changed, or unidentifiable directory receives no write.
A file or reparse point at the old name returns `ERROR_DIRECTORY` for this grant. Only a
plain folder that opens but lacks identity can return `ERROR_NOT_SUPPORTED` for the identity
check. A changed entry cannot disable restoration of other folders.

Local bound directories expose the optional `IFileSystemBoundDirectory` interface. It visits
exact immediate names with their attribute flags, including hidden names, on the retained directory
object. The directory needs a `FILESYSTEM_BIND_READ_CONTENT` or `FILESYSTEM_BIND_PIN_DIRECTORY` grant.
The Local provider serializes the cursor on each bound object and refuses a second simultaneous
listing with `ERROR_BUSY`. Each borrowed name is valid only for the callback. A visitor result other than `S_OK`
ends enumeration and is returned unchanged. Child binding accepts one leaf and opens it relative
to that same directory without following a reparse point. Local traversal refuses reparse entries.
A successful child binding returns one owned object whose identity and optional revision follow the
same contract as a top-level binding. `FILESYSTEM_BIND_PIN_DIRECTORY` is valid only for a plain
directory. It requests listing access and withholds write and delete sharing. It confers no Delete
authority by itself. A consumer must explicitly request `FILESYSTEM_BIND_DELETE` for each mutation.

The local provider binding supports no-follow nonzero `FILE_ID_INFO` identity, regular-file reads
through a duplicate of the retained content-capable handle, handle-bound metadata writes, exact
conditional rename/delete, bounded exact-handle link reads, and exclusive visible file/link stage
creation/publication. The Local link route parses only name-surrogate symlink/junction payloads,
performs the selected-root/sparse transform without opening the target, and publishes through the
same conditional stage authority used by regular files. Content reads do not
reopen the pathname and therefore remain attached to the exact object after a concurrent rename or
replacement. A binding requested with `FILESYSTEM_BIND_DELETE` retains delete access and admits
only read sharing; this deliberately excludes concurrent write/delete/rename opens while a Local
Managed Move reads and conditionally removes that exact object. Failure to acquire that stronger
per-item binding is a Copy-only/source-kept downgrade, never permission to use pathname cleanup. It
classifies a reparse object as Link only for a name-surrogate
reparse tag; non-name-surrogate WOF/cloud/dedup-style reparses retain their regular-file/directory
kind. Local advertises `boundDelete`, `conditionalDelete`, `exclusiveStage`, and
`conditionalPublish` only because these paths are executable and contract-tested. Replacement
moves the exact expected destination handle to a recognizable `<name>.<32 hex>.rs-bak` sibling, publishes the
stage with no-replace semantics, and deletes/restores only retained handles. A replacement race is
never overwritten or pathname-deleted; uncertain cleanup retains a visible Possible artifact.

`FILE_ID_INFO` success with an all-zero `FILE_ID_128` is Unsupported, never a persistent object ID
and never equal to another zero ID. For an object created exclusively by the current operation, Local
may fall back to a distinct lifetime-scoped capability consisting of the retained exact creation
handle plus a cryptographically random nonce. That capability authorizes only operations on that
owned stage while the handle remains retained. It cannot be reopened by path, serialized, cached,
used for a pre-existing source/destination, or replaced by the 64-bit file index from
`BY_HANDLE_FILE_INFORMATION`. If the exact retained handle cannot prove an operation's result, the
provider reports Unknown and preserves the artifact for reconciliation.

Local `exclusiveStage` is executable on a destination only when exclusive creation returns either
the persistent nonzero identity or the exact retained-handle stage capability. Unsupported
persistent identity alone does not reject a just-created stage, but failure to retain exact stage
authority returns `ERROR_NOT_SUPPORTED` before an unsafe publish/cleanup route is selected. Direct
Local file, link, and directory stage paths report every `AbortOwnedObject` result; they never
discard cleanup failure merely because final publication is exactly NotPublished.

Optional `IFileSystemMoveWithExpectedSource` (`c7c5b988-1495-4cda-ac32-5b5dff603186`) lends
a regular file's existing no-follow source binding to one native Move call. The host uses
this entry for an ordinary drive-letter file on fixed Local storage when both endpoints
share a root, both names are distinct beyond casing and exact identity is available.
Use the normal discovery, issue and single item-completion callbacks. Bind the current
file with read-attributes and delete access, sharing reads and writes but excluding
other renames. Confirm identity and plain-file shape on that handle and use it for the
rename. Repeat the check on each attempted name. A mismatch refuses the attempt.
Never fall back to moving a path after a guarded refusal. A regular file cannot be
reclassified as a directory merge. Compare the observed source against the admitted
identity before a source-only removal decision. New names require no-replace.
No existing method, options size or mutation-receipt layout changes.

After a failed handle rename, check each name once against the held identity. Success
requires the expected object at the target, no longer at the original name and no
definitive collision. Check exact spelling for a case-only change. A second hard link
does not prove a rename. With the original still present, a collision is a known
refusal. A lost reply with both names matching remains indeterminate. The
[Windows rename rules](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-fsa/87f86c9b-6c2a-4803-84b7-131a74a434fa)
treat an arriving hard link to the same file differently from a new occupant. No-replace
protects a different object, but the file system can accept a rename onto the same file
and remove the old link. Do not promise a collision for that last-instant alias.

The same name-surrogate test is mandatory at the Local Native Move collision boundary. A destination
with `FILE_ATTRIBUTE_REPARSE_POINT` is a Destination link only when its tag is a name surrogate;
WOF, cloud-placeholder, dedup, and other non-name-surrogate tags remain ordinary file/directory
objects for typed conflict classification. Failure to query the tag is fail-closed and never grants
Replace link.

Local Native Copy uses that same tag-aware kind at every root/child/destination-ensure branch.
Preserve/Skip is applied only to name-surrogate symlink/junction objects. WOF, cloud-placeholder,
dedup, and other non-name-surrogate objects continue through ordinary file copy or directory merge;
an unavailable tag stops before publication instead of guessing Link or offering Replace link.

Local bound regular objects also expose `IFileSystemBoundMetadata`. The provider copies MOTW,
non-default ADS, and NT backup EA records from the retained source handle to the exact owned stage,
applies sparse and EFS controls before content (compression inherits from the destination folder
as in File Explorer), restores basic metadata after named-stream
writes, and reports destination-inherited security as informational (a replaced protected DACL as
changed, an unreadable descriptor as lost). The host re-applies basic metadata
through the exact published authority after stage promotion because promotion clears staging-only
Hidden/Temporary state. Any failed feature is returned in the exact loss mask; it is never silently
claimed from the JSON profile.

#### Inline Rename

Base Rename capability admits a task. Executing the task also requires qualified mutation authority.

| Provider path profile | Base `rename` claim | Object binding / conditional rename | Current host behavior |
|---|---:|---:|---|
| Local FileSystem | `true` | Implemented and contract-tested | `RenamePlan(InlineRename)` executes on a File Operations worker with exact binding, or through qualified corroboration when its parent chain and source lack exact identity. |
| FileSystemDummy | `false` by default. Enabled per instance in the owned selftest. | Probed same-parent source token in the selftest | The fixture verifies single-item inline Rename to a free sibling. An occupied name offers Keep both or Cancel. |
| Connection Manager FTP, SFTP and SCP | `true` | Probed same-parent source token | Inline Rename uses the provider's listing and server Rename rules. The scheduled opt-in also admits Batch Rename and Change Case. |
| Other providers advertising `rename: true` without exact, corroborated or probed authority | `true` | Additional provider qualification required | Preparation refuses before mutation and the failed task remains visible. |
| Any profile advertising `rename: false` | `false` | Unavailable | Admission rejects before task publication and FolderView shows its pane error overlay. |

Providers execute exact Inline Rename through `IFileSystemObjectBinding::BindObject` with
`FILESYSTEM_BIND_RENAME` and `IFileSystemBoundObject::RenameIfUnchanged`. A failed bound mutation
grants no authority for pathname `RenameItem`.

The optional `IFileSystemProbedRename` source token holds provider facts for a selected item,
its parent, and its root. Preparation keeps the parent interlock conservative. Execution rechecks
the captured facts and the proposed sibling. A current occupant permits a known collision before
dispatch. Keep both validates another sibling and repeats the check. Cancellation and stale facts
refuse mutation. Only the bound-object route can grant Replace. The Dummy witness keeps both
objects on collision and tests final spelling, cancellation and changed-source refusal.

The built-in Local provider's `IFileSystemCorroboratedRename` capture requires a successful
no-follow open of a regular file or directory and an explicitly unsupported exact-ID query.
A missing object, failed open, error from the identity query, or reparse point ends capture.
The token compares protection attributes, file size where applicable, creation and write times,
and available volume serial and legacy file index. A different object with identical observed
facts can pass the comparison.

Capture and execution open the drive or share root and each plain descendant through the prior
held directory. Read-list access with no DELETE sharing pins the namespace. A remote root must
report an online SMB 2 or later transport from its open handle. Every directory must supply
an exact ID or a matching nonzero legacy index and volume observation. Capture
releases all handles. Both phases open the source for read-data and attributes so SMB metadata
caching cannot give capture an older write time. Execution checks the lineage again, opens the
source relative to the pinned parent with DELETE access and without write or delete sharing,
and compares the captured source facts. It checks cancellation before dispatch and submits one native `FileRenameInformation`
operation on that source handle. The new name is a simple sibling leaf with a null root and
replacement disabled. The case-only result requires the requested spelling from the guarded
parent. The route creates no backup or temporary sibling.

The receipt reports whether the mutation call was entered and supplies `FileSystemItemMutationResult`.
A refused call before dispatch proves no application mutation. It can leave source disposition
unobserved if revalidation failed. The host records publication as NotAttempted and retains the
failure reason. A known collision keeps both names. A missing or contradictory receipt or
unconfirmed result after dispatch yields an indeterminate outcome and ends recovery.
#### Scheduled probed Rename

A provider without object binding can opt into Batch Rename and Change Case through
`IFileSystemScheduledProbedRename` and `IFileSystemIO`. It captures a same-parent token and a
supported source kind for each row. Captures retain provider-observable corroboration. They carry
no exact object identity or Replace authority. A successful row must leave independently captured
rows usable after the directory metadata changes caused by that row. The host retains its shared
dependency, conflict preflight, cancellation and per-row receipt rules. Uncertain dispatch retires
the affected token. [FTP, SFTP and SCP provider behavior](../FileSystem/FileSystem_FtpSftpScp.md#scheduled-rename)

#### Provider path-name identity (`names`) (mandatory)

`names` is the provider-native rule for deciding whether two plugin-path components or full
plugin paths identify the same item inside one path profile. It is path-name identity only and does
not replace bound object/revision identity.

Required `names` fields:

- `pathTextStableIdentity`: MUST be `true` when canonical plugin path text uniquely identifies one item in this instance. Providers that allow duplicate display names in one parent MUST encode a stable disambiguator in plugin paths before setting this to `true`; otherwise they MUST set it to `false`.
- `comparison`: MUST be exactly one of the two concrete relations below. `unknown` is illegal.
  - `ordinalCaseSensitive`: UTF-16 code-unit equality; no locale folding and no Unicode normalization.
  - `ordinalIgnoreCase`: Windows ordinal case-insensitive equality, equivalent to `CompareStringOrdinal(..., TRUE)` for equality. This is accent-sensitive and normalization-sensitive; composed and decomposed Unicode remain distinct unless the provider itself canonicalizes them in path text.
- `normalization`: MUST be `none` until the host implements another advertised value.
- `preferredSeparator`: The separator the provider emits for canonical plugin paths, usually `"\\"` for local Windows-like providers and `"/"` for remote/object/archive providers.
- `acceptedSeparators`: The separators the provider accepts as equivalent during path parsing. Local Windows-like providers usually accept both `"\\"` and `"/"`; object and URL-like providers usually accept only `"/"`.
- `casePreserving`: `true` when the provider preserves display casing even if identity is case-insensitive.
- `caseOnlyRename`: MUST be one of `supported`, `noOp`, `unsupported`, or `notApplicable`. Case-only rename means source and destination components differ as text but compare equal by `comparison`.

Host obligations:

- The canonical typed helper MUST map the returned comparison/separator/case fields
  into one `FileSystemPathIdentity` profile and reuse it only within the returned
  provider/profile/root identity.
- Maps and caches MAY use folded keys for speed only when the helper owns the key algorithm; callers MUST verify key hits with the helper equality relation before treating them as equal.
- The shared ordinal-ignore-case key builder folds UTF-16 units separately, preserves surrogate units, and validates each non-ASCII BMP mapping and the resulting component with `CompareStringOrdinal`. Whole-string Unicode uppercase mapping can merge supplementary names that the ordinal relation keeps distinct and is not a compatible key algorithm. Refused keys use the exact raw relation; valid supplementary names remain keyable for rename consumers that require component keys. Native regression coverage checks the complete single-unit UTF-16 space plus explicit supplementary, contextual and emoji samples; this is not an exhaustive arbitrary-string proof.
- If `pathTextStableIdentity` is false, `comparison` is invalid, `normalization` is unsupported, or another required field is invalid, predictive planners reject before mutation rather than guessing.
- User text features such as case-insensitive search/replace, sorting labels, or macro-name lookup are not path identity decisions. They MAY use UI text semantics, but those helpers MUST NOT be reused for collision/dependency/refresh/undo decisions.
- For a provider whose `names.comparison` is `ordinalIgnoreCase` — notably the **local Windows file system** (`builtin/file-system`) and its local-equivalent (`builtin/file-system-dummy`) — the host MUST apply exactly Windows ordinal case-insensitive equality (`CompareStringOrdinal(left, -1, right, -1, TRUE) == CSTR_EQUAL`) at **every** path-identity decision site for that provider, with no per-site variation. The host MUST NOT substitute `CharUpper*`/uppercase folding, `LCMapStringEx`/invariant-lowercase folding, `_wcsicmp`, or `std::filesystem::path` equality for that relation. When a local pane has no live `IFileSystem` instance, the host MUST use the default local `ordinalIgnoreCase` profile rather than a guessed relation.

Provider obligations:

- Providers MUST declare the relation they actually enforce for siblings in the current instance, not a convenient UI sort relation.
- If behavior varies by connection, server, bucket, archive, mount, or path, the provider returns the exact relation from `GetRouteFacts`. It never returns an unknown enum.
- Providers keep rename collision behavior consistent with `GetChildNameCollisionKey`; without an overwrite grant an existing sibling with the same key fails. The key may encode stricter provider/path-scoped equivalence than the general component comparison and is the executable sibling-collision authority.
- A provider that cannot atomically enforce publish-if-absent/no-replace MUST advertise the affected same-provider Copy, Move, and Rename operations as false. Its direct no-overwrite entry points MUST return `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)` before endpoint work; a prior absence probe, process-local lock, or unconditional rename is not a conditional-publication primitive.

Current built-in provider declarations:

| Provider | `pathTextStableIdentity` | `names.comparison` | Separators | `caseOnlyRename` | Notes |
|----------|--------------------------|-----------------------|------------|------------------|-------|
| Local FileSystem (`builtin/file-system`) | `true` | `ordinalIgnoreCase` | preferred `"\\"`, accepts `"\\"` and `"/"` | `supported` | Host treats local paths as Windows ordinal case-insensitive for collision/dependency planning. Per-directory Windows case-sensitive mode is not a supported Batch Rename surface until a path-scoped identity extension exists. |
| FileSystemDummy (`builtin/file-system-dummy`) | `true` | `ordinalIgnoreCase` | preferred `"\\"`, accepts `"\\"` and `"/"` | `supported` | Mirrors the local Windows-like identity relation for deterministic offline testing. |
| 7-Zip (`builtin/file-system-7z`) | `true` | `ordinalCaseSensitive` | preferred `"/"`, accepts `"/"` | `notApplicable` | Same-provider mutation is unsupported; archive entry paths remain exact text identities. |
| Google Drive (`builtin/file-system-gdrive`) | `true` (R0f-GDrive: exposed names are unique per folder; duplicates carry the `[id:...]` decoration and an ambiguous text fails closed with `ERROR_DUP_NAME`) | `ordinalCaseSensitive` | preferred `"/"`, accepts `"/"` | `notApplicable` | Same-provider mutation is unsupported today. Display names are case-distinct, so the concrete relation is `ordinalCaseSensitive`; fail-closed comes from `pathTextStableIdentity = false` (duplicate display names), not from an `unknown` comparison mode. |
| Microsoft Drive (`builtin/file-system-onedrive-personal`, `builtin/file-system-onedrive-business`, `builtin/file-system-sharepoint`) | `true` | `ordinalIgnoreCase` | preferred `"/"`, accepts `"/"` | `supported` | The provider's sibling lookup and debug Graph model are case-insensitive. |
| Curl SFTP/SCP (`builtin/file-system-sftp`, `builtin/file-system-scp`) | `true` | `ordinalCaseSensitive` | preferred `"/"`, accepts `"/"` | `notApplicable` | POSIX-like remote paths are exact UTF-16 component identities after protocol decoding. Same-provider Copy, native Move (files and directories through one server rename), Rename, and Delete are admitted; rename overwrite has no atomic no-replace primitive, so overwrite is the rollback-sibling sequence, and a directory-onto-directory destination is a known `ERROR_FILE_EXISTS` non-commit that the host continues as a rename merge. |
| Curl FTP (`builtin/file-system-ftp`) | `true` | `ordinalCaseSensitive` (conservative default; the proven relation when the connection can determine it) | preferred `"/"`, accepts `"/"` | `notApplicable` | FTP path text uniquely identifies items (no duplicate display names), so `pathTextStableIdentity` is `true`. Server case behavior varies, but the plugin MUST declare a concrete relation — never `unknown`. Same-provider Copy, native Move (files and directories through one `RNFR`/`RNTO`), Rename, and Delete are admitted; `RNTO` has no atomic no-replace primitive, so overwrite is the rollback-sibling sequence, and a directory-onto-directory destination is a known `ERROR_FILE_EXISTS` non-commit that the host continues as a rename merge. |
| Curl IMAP (`builtin/file-system-imap`) | `true` | `ordinalCaseSensitive` | preferred `"/"`, accepts `"/"` | `notApplicable` | Same-provider rename/move is unsupported. |
| MTP/PTP (`builtin/file-system-mtp`) | `true` after the plugin encodes object identity suffixes (device roots are plain friendly names) | `ordinalCaseSensitive` | preferred `"/"`, accepts `"/"` plus `mtp:/`, `mtp://`, and slash-rooted input | `supported` only where the device accepts rename | WPD object display names may be duplicated; plugin paths MUST carry reversible percent-encoded full `devpuid:`/`devid:` device keys and `puid:`/`oid:` object identities. Full-token comparison is ordinal case-sensitive; ambiguous unsuffixed mutation fails closed. |
| S3 (`builtin/file-system-s3`) | `true` | `ordinalCaseSensitive` | preferred `"/"`, accepts `"/"` | `supported` | Object keys are exact byte/text identities after the plugin's UTF-16 path decoding. |
| S3 Table (`builtin/file-system-s3table`) | `true` | `ordinalCaseSensitive` | preferred `"/"`, accepts `"/"` | `notApplicable` | Same-provider mutation is unsupported. |

Current typed route/namespace declarations:

| Provider/profile | Cancellation route | Namespace | Executable mutation summary |
|---|---|---|---|
| Local fixed-volume `local-win32` | bounded | real container | Copy/Move/native Move/Delete/Recycle/Rename/Create Directory plus exact binding/publication/link facts |
| Local SMB `local-win32-smb` | bounded (R0f-SMB: the shared synchronous-I/O cancel watch aborts a stuck call with `CancelSynchronousIo`) | real container | Same executable mutations as `local-win32`: Copy/Move/native Move/Delete/Recycle/Rename/Create Directory plus exact binding/publication/link facts |
| 7-Zip `7z-archive` | bounded | provider virtual folder | read/properties/export Copy only |
| Curl FTP/SFTP/SCP | provider watchdog (R0f-Curl: every transfer and control command polls the host's operation control) | provider virtual folder | Copy, native Move, Delete, Rename, Create Directory, read and write through the central routes |
| Curl IMAP | uncontained | provider virtual folder | read/open/properties only; admission refuses the uncontained route as either transfer endpoint (I35 XP-08) |
| Dummy `dummy-local` | bounded | real container | deterministic Copy/Move/native Move/Create Directory test route |
| Google Drive (writable profile) | provider watchdog (R0f-GDrive) | provider virtual folder | Copy, native Move, Delete, Rename, Recycle, Create Directory, read and write; names are unique per folder (`pathTextStableIdentity: true`, duplicates carry the `[id:...]` decoration) |
| Google Drive read-only connection profile (same `google-drive` profile id) | provider watchdog (R0f-GDrive) | provider virtual folder | read/export Copy only; the connection profile keeps its route read-only |
| Microsoft Drive `microsoft-drive-graph` | provider watchdog (R0f-Graph) | provider virtual folder | Copy, native Move, Rename, Recycle (`operations.recycle: true`, `operations.delete: false`; the Graph permanent-delete endpoint stays unavailable), Create Directory, read and write |
| MTP `mtp-device-storage` | provider watchdog, 30 s | provider virtual folder | read/write/Copy/Move/Create Directory depend on current device state; positive concurrency bounds do not grant a false operation bit; overwrite replaces only the occupant decided on (C9) |
| S3 `s3-flat-prefix` | provider watchdog (R0f-S3: the CRT continue handler polls the operation control on every request plus bounded connect, stall-monitor, and retry policy) | provider virtual folder | Copy, Move, native Move, Delete, Create Directory, read and write; Rename and Recycle false; mutations act on the object key resolved at commit |
| S3 Tables `s3-table-read-only` | uncontained | provider virtual folder | read/properties only; admission refuses the uncontained route as either transfer endpoint (I35 XP-08) |

Providers advertising `caseOnlyRename: "supported"` MUST execute a requested case-only leaf rename rather than collapse it as a self/no-op. Microsoft Drive treats a same-item-id request with different leaf casing as a Graph name PATCH; only an exact textual source/destination match is a no-op. Curl FTP/SFTP/SCP advertise `notApplicable` while their Rename capability is disabled.

### 4e. Transfer Hints (`IFileSystem::GetTransferHints`)

Provides host-tuning hints for cross-filesystem bridge buffering and progress cadence.

The host uses this to:
- choose the active bridge buffer size from the host default plus endpoint-specific hints,
- classify whether the source/destination path benefits from larger batches,
- tune bridge progress cadence without changing user-visible copy/move policy.

Normative rules:
- `path` MUST be interpreted in the plugin's own path space.
- The host MUST call `GetTransferHints(...)` separately for the source endpoint (`FILESYSTEM_TRANSFER_SOURCE_READ`) and the destination endpoint (`FILESYSTEM_TRANSFER_DESTINATION_WRITE`).
- Callers MUST initialize `FileSystemTransferHints::sizeBytes` before the call; implementations MUST validate it.
- Implementations SHOULD return meaningful `preferredBufferBytes` / `preferredProgressPeriodMs` when the transport characteristics are known.
- `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)` is valid when the plugin has no meaningful hint for that path.

### 4f. Storage Characteristics (`IFileSystem::GetStorageCharacteristics`)

Provides storage classification for host-side Auto concurrency and diagnostics.

The host uses this to:
- resolve `concurrencyMode = auto` into an effective copy/move or delete budget,
- emit task diagnostics describing the resolved storage class and budget,
- apply the min-of-source/destination budget for bridged copy/move operations.

Normative rules:
- `path` MUST be interpreted in the plugin's own path space.
- Callers MUST initialize `FileSystemStorageCharacteristics::sizeBytes` before the call; implementations MUST validate it.
- Plugins with non-volume-backed storage (cloud, virtual, memory) SHOULD still return a meaningful classification rather than a Win32-volume approximation.
- The host treats this call as the authoritative plugin-to-host classification; it does not infer storage behavior from plugin type.

Local's physical-medium probe cache is per provider instance and keyed by the
case-folded lexical volume root. Before reuse, Local MUST resolve the current
openable backing volume identity. A cache hit requires that stable volume GUID,
lexical drive context, and drive type still match the retained entry. The probe
MUST open the exact resolved identity used for that validation. A changed GUID
replaces the entry for that lexical root; an unavailable stable GUID bypasses
and clears reuse of the physical-probe entry. SUBST storage probes may resolve
through the alias to its backing volume GUID, while route-root identity remains
lexical as specified above. Network classifications do not require a physical
medium probe or retained cache entry.

Diagnostic/extension capabilities JSON (version 2; never executable route authority):

```json5
{
  "version": 2,
  "pathProfile": "provider-profile-id",
  "rootId": "opaque-provider-root-id",
  "operations": {
    "copy": true,
    "move": true,
    "nativeMove": true,
    "delete": true,
    "rename": true,
    "createDirectory": true,
    "properties": true,
    "read": true,   // supports enumeration + IFileReader
    "write": false,
    "recycle": false
  },
  "concurrency": {
    "copyMoveMax": 4,
    "deleteMax": 8,
    "deleteRecycleBinMax": 2
  },
  "transfer": {
    // Plugin ids are long-form ids (PluginMetaData.id), case-insensitive.
    // "*" means any plugin id.
    "export": { "copy": ["*"], "move": ["*"] }, // this plugin may be the SOURCE when destination id matches
    "import": { "copy": ["builtin/file-system"], "move": [] } // this plugin may be the DESTINATION when source id matches
  },
  "identity": {
    "object": "none",
    "revision": "none",
    "boundDelete": false,
    "conditionalDelete": false
  },
  "publication": {
    "exclusiveStage": false,
    "conditionalPublish": false,
    "committedSize": false
  },
  "verification": {
    "hostReadback": false,
    "providerProof": "none" // "none" or "blake3-bound-object"
  },
  "links": {
    "preserveFileLink": false,
    "preserveDirectoryLink": false,
    "retargetInTree": false,
    "exactLinkRemoval": false
  },
  "metadata": {
    "motw": "unknown",
    "alternateStreams": "unknown",
    "extendedAttributes": "unknown",
    "sparse": "unknown",
    "efs": "unknown"
  },
  "cancellation": {
    "abort": false,
    "deadline": false,
    "routeClass": "bounded",
    "providerWatchdogTimeoutMs": 0
  },
  "names": {
    "pathTextStableIdentity": true,
    "comparison": "ordinalIgnoreCase",
    "normalization": "none",
    "preferredSeparator": "\\",
    "acceptedSeparators": ["\\", "/"],
    "casePreserving": true,
    "caseOnlyRename": "supported",
    "maxComponentUtf16": 255
  },
  "directories": { "model": "native" }
}
```

`verification.hostReadback` declares that the exact published binding can open a content reader for
host BLAKE3 readback. `verification.providerProof == "blake3-bound-object"` declares the optional
bound proof above. Both are executable path-profile claims and require contract tests; neither is
object identity or deletion authority. Missing `verification`, an unknown proof string, or a
non-boolean `hostReadback` fails capability parsing closed.

The five metadata strings are path-profile summaries (`preserved`, `reported-loss`, or `unknown`),
not executable per-item proof. Exact bridge transfer uses `IFileSystemBoundMetadata`; missing or
failed exact results are surfaced as loss/change outcomes even when the profile says `preserved`.

`operations.move` and `operations.nativeMove` are deliberately separate required booleans:

- `move` declares that the provider Move entry point is available for the requested profile. It is
  operation admission only and is never proof that the engine may select the Native Move strategy.
- `nativeMove` declares that the profile has a provider/OS-native Move route. The engine may use it
  only after qualifying the exact source and destination profiles and every provider-specific pair
  predicate and passes `FILESYSTEM_MOVE_NATIVE_ONLY`. A provider whose `MoveItem` cannot disable
  copy/delete fallback for the queried profile MUST report `nativeMove: false`.
- There is no separate link proof for Native Move. A Move never applies the link policy, so
  `nativeMove: true` admits Native Move for every item shape (regular file, directory tree, link
  object) on one qualified endpoint.

`operations.createDirectory` is also a required Boolean. It admits only
`IFileSystemDirectoryOperations::CreateDirectory` for the queried parent/candidate path profile; it
does not place the command inside `StartOperation` and it does not authorize a Win32 fallback. The
host queries both the concrete parent and the joined candidate with `FILESYSTEM_CREATE_DIRECTORY`,
requires matching non-empty `rootId`/`pathProfile` and executable `names` semantics, and rejects a
provider-native separator, component-limit, or containment violation before mutation. A provider
must return `false` when directory creation is synthetic, session-only, or unsupported.

For a Move request, the Copy export/import pair may admit only `CopyOnly`: publish through Copy,
never call source Delete, retain the source, and report `Copied; source kept`. The separate Move
pair is one necessary fact for managed destructive Move. Managed additionally requires
`identity.boundDelete`, `identity.conditionalDelete`, `publication.exclusiveStage`,
`publication.conditionalPublish`, and both optional binding interfaces for the concrete endpoints.
If the Copy pair is proven but any of those destructive facts is absent, selection is Copy-only.
An empty Move pair therefore prohibits managed copy-delete, not the safe Copy-only downgrade.

Missing either field, a non-boolean value, or an otherwise incomplete required v2 section is a
provider-contract violation and fails capability parsing closed. `S_OK` plus `{}` is invalid.

#### Built-in capability-v2 profile matrix

The following rows are the mandatory Phase 0 declarations for every shipped profile. They are
executable safety claims, not documentation inferred from method existence. `C/M/N/D/K/R/W` means
same-provider Copy, Move entry point, qualified native Move, Delete, Create Directory, Read, and
Write. A provider may
change a row only with the matching provider spec and a contract test that calls every newly true
operation for that exact profile. `links.retargetInTree` is reserved for the optional retarget plan and is `false`
for every shipped profile: File Operations copies link payloads literally (`FileSystem_FileOperations.md`,
"Link policy: literal Preserve"), so no profile may claim an in-tree rewrite.

| Provider/profile | Operations and transfer | Identity and publication | Links, metadata, cancellation, directories | Safe strategy consequence |
|---|---|---|---|---|
| Local `local-win32` | `C/M/N/D/K/R/W=true`, Recycle true; Copy/Move import/export `*` | No-follow `FILE_ID_INFO` identity plus exact metadata/regular-file reader binding; no revision; bound/conditional delete and exclusive/conditional publication true; committed size; verification host readback plus exact bound-object BLAKE3 proof | Every provider Move mode is one native rename only and contains no folder-merge or copy/delete fallback; recursive Copy queues only bounded file/reparse work, walks directories with O(depth) state, caps depth/entries/path text/ancestor metadata at 128/4,096/16 MiB/8 MiB, and restores newly created directory metadata post-order; Managed link preservation is literal: the stored target text and relative flag are copied unchanged (File Operations literal Preserve), so `retargetInTree=false`; exact MOTW/ADS/EA/basic/sparse/compression/EFS transfer with security-change reporting; bound regular-file reader pending-I/O Cancel/deadline proved, profile-wide Abort/deadline false; `bounded/0`; native directories | Qualified fixed-volume work remains admitted. UNC and mapped-remote paths return the `local-win32-smb` profile below with the same admitted mutations. Same-volume Move of a regular file, a directory tree, or a link object is Native (one rename). A directory onto an existing directory is the host rename merge: each child relocated by one provider rename, emptied source directories removed by exact `DeleteIfUnchanged`. Cross-volume Move uses Managed. Direct provider folder-merge/cross-volume Move fails source-kept. |
| Local SMB `local-win32-smb` | Same declarations as `local-win32` (`C/M/N/D/K/R/W=true`, Recycle true; Copy/Move import/export `*`) | Same no-follow `FILE_ID_INFO` binding, publication, and proof declarations | Same link, metadata, and walker declarations; `bounded/0` through the shared synchronous-I/O cancel watch that aborts a stuck call with `CancelSynchronousIo` (R0f-SMB) | UNC and mapped-remote paths are admitted with the same strategies as `local-win32`; a share that stops answering ends the blocked call through the cancel watch instead of holding the task. |
| Dummy `dummy-local` | `C/M/N/K/R/W=true`; Delete/Rename/Recycle false; Copy/Move import/export `*` | No object/revision binding and no conditional publication/delete | Link objects are not representable; metadata unknown; Abort/deadline false; `bounded/0`; native directory model | `FILESYSTEM_MOVE_NATIVE_ONLY` performs the deterministic locked node relocation/merge and rejects unknown modes before work. It is not evidence that another provider with the same operation bits has native authority. Managed destructive Move, Delete, Rename, and Recycle are unavailable. |
| 7-Zip `7z-archive` | `K=false`; mutations/write false; Read/properties and Copy export true | No object/revision or publication/delete proof | Link proof false; metadata unknown; Abort/deadline false; deterministic `bounded/0`; virtual directories | Read-only Copy source. Move, import, rename, delete, Create Directory, and recovery mutation are unsupported. |
| Curl `curl-remote-path` (FTP/SFTP/SCP) | `C/M/N/D/K/R/W=true`, Rename true, Recycle false; Copy import/export `*`, no Move bridge | Path identity only (`object: none`, no revision); no bound/conditional delete or conditional publication; committed size through the writer digest | Link proof false; metadata reported lost; every transfer and control command polls the host's operation control through libcurl's progress callback plus the transport timeouts, `providerWatchdog` with deadline (R0f-Curl); the reader implements the operation-control interface so a blocked Read ends on cancel; provider-virtual directories | Same-provider Copy, Move, native Move (one server rename for a file or a directory on one connection; a directory onto an existing directory continues as the host rename merge; another connection is Copy-only), Delete, Rename, Create Directory, and bridge Copy are admitted through the provider-owned watchdog. Mutations act on the path the server lists at commit; the host's exact-authority routes stay unavailable, so overwrite and Permanent Delete act on the name, and the Permanent Delete card says that this location deletes by name (C10). |
| Curl `imap-mailbox` | `K=false`; Copy/Move/native/Delete/Rename/Recycle/write false; Read/properties true; Copy export only | `imapUid`, no revision or conditional delete/publication | Link proof false; metadata reported lost; Abort/deadline false; `uncontained/0`; provider-virtual directories | Inspection remains available. Every File Operations mutation route is rejected before task creation. |
| Google Drive `google-drive` | `C/M/N/D/K/R/W=true`, Rename and Recycle true; Copy import/export `*`, no Move bridge | Provider file ID (`object: providerItemId`, `revision: version`); `pathTextStableIdentity: true` with the `[id:...]` decoration for duplicate names; no bound/conditional delete or conditional publication; committed size through the writer digest | Link objects are not representable; metadata reported lost; every transfer polls the host's operation control through libcurl's progress callback plus the connect and hard request timeouts, `providerWatchdog` with deadline (R0f-GDrive); provider-virtual directories | File Operations and Create Directory are admitted through the provider-owned watchdog; a read-only connection profile keeps the same profile id and its route read/export-only. Mutations resolve the file ID at commit; Permanent Delete pins the file ID while the task prepares and deletes only that file (`IFileSystemIdentityDelete`, C10). |
| Microsoft Drive `microsoft-drive-graph` | `K=true`; Move/native Move/Rename/read/write and Recycle true; same-provider Copy and permanent Delete false; Copy import/export `*`, no Move bridge | Provider item ID + ETag (`object: providerItemId`, `revision: etag`); Recycle resolves and consumes one stable item ID; committed size through the writer digest; no bound/conditional permanent delete or conditional publication | Link objects are not representable; metadata reported lost; operation-control polling around every WinHTTP step plus the resolve/connect/send/receive timeouts, `providerWatchdog` with deadline (R0f-Graph); provider-virtual directories | Move, native Move, Rename, Recycle, Create Directory, and bridge Copy are admitted through the provider-owned watchdog. Delete is Recycle by stable item ID; no permanent-delete route exists. Overwrite resolves the occupant by item ID and ETag before the first write and fails closed on a zero modification time. |
| MTP writable `mtp-device-storage` | `K=true`; Copy/Move/read/write true; native/Delete/Rename/Recycle false; Copy import/export, no Move bridge | Provider persistent ID, no revision; committed size; conditional replace through `IFileWriterExpectedReplacement` on the persistent ID resolved at the decision (C9); no bound/conditional delete or conditional publication | Link proof false; metadata reported lost; canonical checkpoints plus watchdog/backend cancel/quarantine and unload gating; `providerWatchdog/30000`; staged-file writer has zero private payload buffer, upload/relay buffers are at most 4 MiB, verification at most 8 MiB, reader request state at most 8 MiB; provider-virtual directories | Qualified Create Directory and transfer routes remain admitted through the provider-owned watchdog. New files use the typed `IFileSystemDirectFinalCreateWriter` route: writes remain private until Commit, which performs one exclusive direct upload and may leave partial content on failure. Known pre-mutation conflict HRESULTs retain the ordinary prompt; other failed Commits report publication Unknown and are not retried. Managed Move without exact publication proof retains its source. Overwrite of an existing file is offered (R3-1): `SupportsAtomicWriterCommit` accepts overwrite flags only because the guarded temp-sibling swap publishes atomically and deletes only the decided occupant. Overwrite recovery uses one exact-parent enumeration and a schema-v3 record containing complete device, temp, and original-destination identities. It mutates only the uniquely rebound temp object when the destination is proved absent or still carries the recorded destination PUID; path/name/size/time/hash hints never grant authority, and old, invalid, replacement-occupied, or ambiguous records are quarantined without mutation. Backend Delete/Rename method availability is not a central executable claim. The legacy Move entry point may choose WPD move or bounded device-stream copy/delete internally, so it is not native authority. Host-managed destructive Move is unavailable; an unproven transfer becomes Copy-only/source kept. |
| MTP read-only/disconnected `mtp-device-storage` | `K=false`; writable operations/import false; Read/properties reflect the live readable profile; native always false | Same persistent-ID shape only when the device can produce it; no revision/delete/publication proof | Same loss/cancellation/directory declarations as the live profile | Capability is instance/device-state honest. No cached writable or Create Directory claim survives read-only, invalid-profile, or disconnected state. |
| S3 `s3-flat-prefix` | `K=true`; Copy/Move/native/Delete/read/write true; Rename/Recycle false; Copy/Move import/export `*` | Object key + VersionId-or-ETag; committed size; public binding flags remain false while provider-native exact-revision logic owns the strategy | Link objects are not representable; metadata reported lost; the CRT continue handler polls the host's operation control on every request armed from the calling thread, plus bounded connect, stall-monitor, and retry policy, `providerWatchdog` with deadline (R0f-S3); the ranged reader implements the operation-control interface and arms every GetObject on its own thread, so a cancel ends an in-flight read within the bound (C8); known-size multipart reserve is exact and four 4-KiB writers retain at most 16 KiB; flat-prefix directories | Copy, Move, native Move, Delete, Create Directory, and bridge transfers are admitted through the provider-owned watchdog. The R0b conditional per-observation Delete and pinned-revision native Move are the provider's own algorithms; the host's exact-authority routes stay unavailable (`boundDelete`/`conditionalDelete` false), so Permanent Delete pins the object's version id or ETag while the task prepares and deletes only that revision (`IFileSystemIdentityDelete`, C10); a prefix keeps the per-observation conditional delete for its descendants. |
| S3 Table `s3-table-read-only` | `K=false`; mutations/write/import false; Read/properties and Copy export true | No object/revision or publication/delete proof | Link proof false; metadata unknown; Abort/deadline false; `uncontained/0`; provider-virtual directories | Inspection remains available. File Operations mutation is rejected before task creation. It is not the S3 directory-bucket profile and never creates markers/directories. |

Only Local `local-win32` currently advertises verification host readback and
`blake3-bound-object`. Every other shipped profile publishes
`{"hostReadback":false,"providerProof":"none"}` until its exact-bound proof/readback route and
contract tests land. General `read: true`, final-path reads, ETags, checksums with weaker/ambiguous
semantics, and method existence are not verification claims.

Detailed provider behavior remains owned by `FileSystem_FtpSftpScp.md`, `FileSystem_Imap.md`,
`FileSystem_GoogleDrive.md`, `FileSystem_MicrosoftDrive.md`, `FileSystem_Mtp.md`, and
`FileSystem_S3.md`. This matrix is the complete normative owner for Local, Dummy, and 7-Zip until
provider-specific files become necessary; creating three empty wrapper specs is not required.

### 4g. Item properties (`IFileSystemIO::GetItemProperties`) (optional)

Provides item properties for non-Win32 paths (and optionally for Win32 paths) so the host can show a themed properties dialog.

Properties are returned via `IFileSystemIO::GetItemProperties(...)` on the active filesystem instance.

Properties JSON (version 1) (minimal shape):

```json5
{
  "version": 1,
  "title": "Properties",
  "sections": [
    {
      "title": "General",
      "fields": [
        { "key": "name", "value": "file.txt" },
        { "key": "path", "value": "/folder/file.txt" },
        { "key": "size", "value": "12.1 KB (12345 bytes)" }
      ]
    }
  ],
  "streams": [
    {
      "name": "Zone.Identifier",
      "sizeBytes": 128,
      "displaySize": "128 bytes",
      "canRemove": true
    }
  ]
}
```

The host treats field values as display text, not typed values; plugins should format sizes for users rather than exposing raw byte counts as the only text. Long field values may wrap in the themed dialog. Plugins that expose shortcut/link/reparse metadata should prefer the same section names and labels used by the built-in local filesystem: `Shortcut` / `Target`, `Internet Shortcut` / `URL` / `Target`, and `Reparse Point` / `Kind` / `Target`.

`streams` is optional and lists named streams for the item. The default unnamed data stream is not listed. `name` is the logical stream name without Win32 `:` delimiters or `:$DATA` suffix. `sizeBytes` is the stream size as an unsigned integer; `displaySize` is the plugin-provided localized/display string; `canRemove` only means the stream is semantically removable if the active filesystem also implements `IFileSystemItemStreams`.

### 4h. Item stream operations (`IFileSystemItemStreams`) (optional)

**UUID:** `{9435eb43-828f-43d3-a9a9-8d9c7f7ebe36}`

Optional mutation interface for per-item named streams surfaced by `IFileSystemIO::GetItemProperties`.

The host obtains this interface via `QueryInterface` on the active `IFileSystem` instance. Plugins that do not support stream deletion omit this interface; the Properties dialog must still show stream metadata from JSON, but removal buttons are disabled.

```cpp
interface __declspec(uuid("9435eb43-828f-43d3-a9a9-8d9c7f7ebe36"))
         __declspec(novtable)
         IFileSystemItemStreams : public IUnknown
{
    // `path` is a filesystem-internal path.
    // `streamName` is the logical name from GetItemProperties JSON, for example "Zone.Identifier",
    // not the Win32 ":name:$DATA" spelling.
    virtual HRESULT STDMETHODCALLTYPE DeleteItemStream(
        const wchar_t* path,
        const wchar_t* streamName
    ) noexcept = 0;
};
```

Return values:

- `S_OK`: stream removed.
- `E_POINTER` / `E_INVALIDARG`: invalid parameters.
- `HRESULT_FROM_WIN32(ERROR_NOT_FOUND)` or equivalent: the named stream does not exist.
- `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)`: backend can list streams but cannot remove them.

#### CreateDirectory

Creates a new directory at the specified path.

**Parameters:**
- `path`: Full path of the directory to create (UTF-16, NUL-terminated).

**Return Value:**
- `S_OK`: Directory created successfully.
- `HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS)`: Target already exists.
- `HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)`: Parent directory does not exist.
- `HRESULT_FROM_WIN32(ERROR_INVALID_NAME)`: Invalid path or directory name (e.g., contains invalid characters for that filesystem).
- `E_POINTER`: `path` is `nullptr`.
- `E_INVALIDARG`: `path` is empty.
- `E_NOTIMPL`: Plugin does not support directory creation (e.g., read-only archives).

#### GetDirectorySize

Computes a file's size or the total size of a directory tree, optionally recursively.

**Parameters:**
- `path`: Existing root item. A regular file returns its size, `fileCount == 1`, and `directoryCount == 0`; a directory counts its children.
- `flags`: Use `FILESYSTEM_FLAG_RECURSIVE` for recursive computation; otherwise only immediate children are counted.
- `callback`: Optional progress callback (may be `nullptr` for synchronous completion without progress).
- `cookie`: Opaque value passed to callback methods.
- `result`: [out] Output result structure (caller must set `result->sizeBytes`) containing totals and status.

**Return Value:**
- `S_OK`: Computation completed successfully.
- `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)` (also stored in `result->status`): Computation completed with best-effort totals after one or more non-root descendants were skipped.
- `HRESULT_FROM_WIN32(ERROR_CANCELLED)`: Operation was cancelled via callback.
- `HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)`: Path does not exist.
- `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)`: The provider cannot determine the selected file root's size; unknown size is not a successful zero-byte result.
- `E_POINTER`: `path` or `result` is `nullptr`.
- `E_INVALIDARG`: `path` is empty.

**Progress Reporting:**
- Plugins SHOULD report progress every 100 entries OR every 200ms, whichever comes first.
- Progress callback includes current totals and the path currently being scanned.
- Plugins MUST check `DirectorySizeShouldCancel` after each successful progress report; a failed progress report is itself a global callback failure.
- When `callback` is non-null, plugins MUST report progress before cancellation checks so cancel/failure paths expose the latest known totals and current path.
- On successful completion, plugins MUST emit one final progress callback with `currentPath == nullptr` and final totals before returning.

**Callback Interface:**
- `IFileSystemDirectorySizeCallback` is NOT a COM interface (no `IUnknown` inheritance).
- Lifetime is managed by the host; the plugin MUST NOT store or release the callback.
- The `cookie` value MUST be passed back verbatim to all callback methods.

**Implementation Notes:**
- Plugins SHOULD skip reparse points (symlinks, junctions) to avoid infinite loops.
- Plugins SHOULD continue siblings after access-denied, path-vanished, sharing/lock, transient network, or device-not-ready errors for individual descendants and report `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)` both as the call result and in `result->status`, while preserving totals for entries that were successfully observed. Missing or denied root paths and structural/global failures remain hard failures.
- The `directoryCount` field excludes the root directory itself.
- Unknown descendant sizes must not be added as known zero bytes. Keep observed file counts, preserve known bytes as a lower bound, and report partial totals. Never wrap any counter or byte sum on overflow.
- Callback failures and cancellation are global failures, even when their HRESULT also describes an eligible descendant error. A later final-progress or cancellation callback must not overwrite a prior root, structural, or other global failure. Successful final progress is followed by the same cancellation check as other progress reports.
- Accumulated skipped-child partial totals are not a global failure: cancellation or failure from final feedback takes precedence over that partial status, while preserving the observed totals.

**Host usage:**
- `FolderWindow` uses `CreateDirectory` for `F7` (Create directory) when available:
  - The host prompts for the new folder name (modal dialog centered on the main window).
  - The host displays the destination path where the folder will be created.
  - When the prompt opens, the entire suggested folder name is selected so typing immediately replaces it.
  - The host suggests the first available localized default name before the user confirms: the base default first, then `... (1)`, `... (2)`, and so on when earlier suggestions already exist in the target folder.
  - Before opening the prompt, and again for the accepted leaf immediately before mutation, the
    host queries `IFileSystemPathCapabilities2` with `FILESYSTEM_CREATE_DIRECTORY` for the concrete
    parent and provider-joined candidate. Both documents must advertise
    `operations.createDirectory: true`, return matching non-empty `pathProfile`/`rootId`, and expose
    stable executable `names` semantics.
  - The host validates the typed folder name as one provider-native component using
    `names.maxComponentUtf16`, `preferredSeparator`, and `acceptedSeparators`; it joins and derives
    parent/leaf with those same semantics, then proves the candidate remains immediately below the
    qualified parent and inside the same root.
  - A provider path is never reinterpreted as Win32 because it is textually absolute. Local native
    `CreateDirectoryW` is permitted only after the exact builtin Local candidate passes capability,
    root, containment, component, and supported-namespace checks. Device, `GLOBALROOT`, and NT
    namespace envelopes fail before the fallback. The built-in Local provider repeats the same
    shared supported-namespace gate inside `IFileSystemDirectoryOperations::CreateDirectory`, so a
    direct in-process QI caller cannot bypass the host invariant.
  - Otherwise the host requires `IFileSystemDirectoryOperations`; missing QI or a false capability
    is unsupported and leaves the namespace unchanged.
  - If `CreateDirectory` returns `E_NOTIMPL`, the host treats the operation as unsupported and shows a localized error message that includes the plugin display name.
- For a flat-prefix object store, a trailing separator is representation syntax, not existence
  proof. `GetAttributes` reports a directory only after an exact marker or a non-empty current
  prefix query; it must not let `CreateDirectory` return `ERROR_ALREADY_EXISTS` for an uncommitted
  synthetic path.
- `FolderWindow` uses `GetDirectorySize` for selection size calculation and properties display.
- If not available, the host treats these operations as unsupported for that plugin.

### 2. IFilesInformation Interface

**UUID:** `{0d9ef549-4e54-4086-8a5c-f9d3e6120211}`

Manages directory enumeration results as a contiguous buffer of `FileInfo` structures. This abstraction avoids STL types for cross-compiler compatibility.

**Creation Rule (Host Side):**
- The host application MUST NOT create an `IFilesInformation` instance directly (not via `RedSalamanderCreate`, not via `new`, not via COM registration).
- `IFilesInformation` instances are only obtained as an **output** from `IFileSystem::ReadDirectoryInfo()`.

```cpp
interface __declspec(uuid("0d9ef549-4e54-4086-8a5c-f9d3e6120211")) 
         __declspec(novtable) 
         IFilesInformation : public IUnknown
{
    // Returns pointer to buffer containing all FileInfo entries
    // Buffer is owned by IFilesInformation instance (caller does NOT free)
    // Valid until IFilesInformation is released
    // Returns E_POINTER if ppFileInfo is nullptr.
    virtual HRESULT STDMETHODCALLTYPE GetBuffer(FileInfo** ppFileInfo) noexcept = 0;

    // Returns how many bytes in the buffer are committed/used by valid FileInfo entries.
    // This is the committed-byte bound the host supplies to PackedFileInfoCursor.
    // Returns E_POINTER if pSize is nullptr.
    virtual HRESULT STDMETHODCALLTYPE GetBufferSize(unsigned long* pSize) noexcept = 0;

    // Returns the allocated capacity of the backing buffer in bytes.
    // This may be larger than GetBufferSize().
    // Returns E_POINTER if pSize is nullptr.
    // May return HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW) if the size doesn't fit in unsigned long.
    virtual HRESULT STDMETHODCALLTYPE GetAllocatedSize(unsigned long* pSize) noexcept = 0;

    // Returns number of file entries in buffer (convenience method)
    // Returns E_POINTER if pCount is nullptr.
    virtual HRESULT STDMETHODCALLTYPE GetCount(unsigned long* pCount) noexcept = 0;

    // Retrieves pointer to specific entry by index (convenience method)
    // Index is 0-based, must be < GetCount()
    // Returns pointer into buffer (caller does NOT free)
    // Returns E_POINTER if ppEntry is nullptr.
    // Returns HRESULT_FROM_WIN32(ERROR_NO_MORE_FILES) if index is out of range.
    virtual HRESULT STDMETHODCALLTYPE Get(unsigned long index, FileInfo** ppEntry) noexcept = 0;
};
```



**Memory Ownership:**
- Plugin allocates buffer during `ReadDirectoryInfo()`
- Plugin owns buffer lifetime (freed when `IFilesInformation` is released)
- Caller must NOT free pointers from `GetBuffer()` or `Get()`
- Buffer remains valid until caller calls `Release()` on `IFilesInformation`

**Read-Only Contract (Required):**
- `ReadDirectoryInfo()` fully populates the results before returning `S_OK`
- After `ReadDirectoryInfo()` returns, the `IFilesInformation` object is **immutable**
- `GetBuffer()`, `GetBufferSize()`, `GetAllocatedSize()`, `GetCount()`, and `Get()` MUST be **side-effect free** and may be called repeatedly (including concurrently)
- `GetBuffer()` MUST NOT clear/reset internal state (e.g., count/used-bytes); it only exposes the already-built results
- Empty directory behavior:
  - `GetCount()` returns `0`
  - `GetBuffer()` sets `*ppFileInfo = nullptr` and returns `S_OK`

**Plugin Implementation Guidance (Internal Writer Path):**
- The plugin implementation should use a private/internal “begin write” + “commit” path to build the buffer during `ReadDirectoryInfo()`, rather than mutating state in `GetBuffer()`.
- This writer API is **not** part of the public COM interface and must not be called by the host.
- Buffered provider facades for 7z, Curl, Google Drive, Microsoft Drive, MTP, and S3 use
  `Common::Plugins::PackedFileInfoBuffer` for checked aggregate/name sizing, `alignof(FileInfo)` entry layout,
  and `Common::Plugins::PackedFileInfoCursor` / `LocatePackedFileInfoRecord` for bounded consumer traversal before the first field read,
  zero/single/multi-entry construction, common query behavior, and bounded `NextEntryOffset` traversal.
  Providers sort and populate metadata before/through that owner; those policies are not shared.
- Local `FilesInformation` remains a resumable streaming/native-enumeration buffer, and FileSystemDummy retains
  its prebuilt fixture-buffer model. They are intentionally not adapters over `PackedFileInfoBuffer`.
  Dummy still aligns every entry to `alignof(FileInfo)` and delegates indexed traversal to the canonical
  checked locator. Mixed-length filename fixtures must pass both indexed and streamed traversal.
- Packed builders MUST reject arithmetic overflow before allocation or offset conversion. Indexed traversal MUST
  reject odd UTF-16 byte counts, short/unaligned offsets, and offsets beyond the committed buffer with
  `HRESULT_FROM_WIN32(ERROR_INVALID_DATA)`.

**Usage Pattern (Primary Method - Bounded Cursor):**

Every host consumer of an ABI-provided `FileInfo` chain MUST check all query HRESULTs and pass the committed
byte count and entry count to `Common::Plugins::PackedFileInfoCursor`. It MUST check that allocated capacity
is at least the committed byte count, and it MUST NOT read any record field before `cursor.Next()` succeeds.
An empty result is valid when count and committed bytes are both zero, even if the backing allocation has
nonzero capacity. A count/byte mismatch or malformed chain fails closed. This is required even when the
provider is expected to be trusted: the chain crosses the plugin ABI boundary.

```cpp
wil::com_ptr<IFilesInformation> info;
THROW_IF_FAILED(fileSystem->ReadDirectoryInfo(L"C:\\Users", info.put()));

unsigned long count = 0;
unsigned long usedBytes = 0;
unsigned long allocatedBytes = 0;
THROW_IF_FAILED(info->GetCount(&count));
THROW_IF_FAILED(info->GetBufferSize(&usedBytes));
THROW_IF_FAILED(info->GetAllocatedSize(&allocatedBytes));
if (allocatedBytes < usedBytes || (count == 0 && usedBytes != 0))
    THROW_HR(HRESULT_FROM_WIN32(ERROR_INVALID_DATA));
FileInfo* buffer = nullptr;
THROW_IF_FAILED(info->GetBuffer(&buffer));
if (count != 0 && (buffer == nullptr || usedBytes < offsetof(FileInfo, FileName)))
    THROW_HR(HRESULT_FROM_WIN32(ERROR_INVALID_DATA));

Common::Plugins::PackedFileInfoCursor cursor(buffer, usedBytes, count);
for (unsigned long index = 0; index < count; ++index) {
    const FileInfo* entry = nullptr;
    THROW_IF_FAILED(cursor.Next(&entry));
    // Use FileNameSize; do not assume null-termination.
    const size_t nameChars = static_cast<size_t>(entry->FileNameSize) / sizeof(wchar_t);
    ProcessFile(std::wstring_view(entry->FileName, nameChars), entry->EndOfFile, entry->FileAttributes);
}
// info released automatically via wil::com_ptr
```

The cursor validates the fixed header, UTF-16 byte count, entry advance and terminal record against both
the advertised count and committed buffer size. Do not advance a raw pointer using provider-supplied
`NextEntryOffset` in a consumer. The `Get(index)` convenience method remains available for isolated indexed
access, but a full enumeration should use the cursor to avoid repeatedly traversing the chain.

**Alternative Usage (Convenience Methods):**

For simpler code, use the convenience methods `GetCount()` and `Get()` for a small number of indexed reads:

```cpp
wil::com_ptr<IFilesInformation> info;
THROW_IF_FAILED(fileSystem->ReadDirectoryInfo(L"C:\\Users", info.put()));

unsigned long count = 0;
THROW_IF_FAILED(info->GetCount(&count));

for (unsigned long i = 0; i < count; i++) {
    FileInfo* entry = nullptr;
    THROW_IF_FAILED(info->Get(i, &entry));
    // Use entry->FileName + entry->FileNameSize (do not assume null-termination).
}
// info released automatically via wil::com_ptr
```

**Note:** `Get(index)` internally traverses the buffer using `NextEntryOffset` and validates records. It does not replace the cursor for bulk iteration.

### 3. FileInfo Structure

Represents a single file or directory entry. Structure layout matches Windows `FILE_FULL_DIR_INFO` for easy mapping from native APIs.

```cpp
typedef struct FileInfo
{
    unsigned long NextEntryOffset;   // Offset to next entry (0 for last entry)
    unsigned long FileIndex;         // File system-specific index
    __int64 CreationTime;            // File creation time (FILETIME format)
    __int64 LastAccessTime;          // Last access time (FILETIME format)
    __int64 LastWriteTime;           // Last modification time (FILETIME format)
    __int64 ChangeTime;              // Metadata change time (FILETIME format)
    __int64 EndOfFile;               // File size in bytes
    __int64 AllocationSize;          // Allocated space on disk
    unsigned long FileAttributes;    // FILE_ATTRIBUTE_* flags
    unsigned long FileNameSize;      // Length of FileName in bytes (not characters)
    unsigned long EaSize;            // Extended attributes size
    wchar_t FileName[1];             // Variable-length file name (use FileNameSize to determine length)
} FileInfo;
```

**Field Notes:**
- **NextEntryOffset**: Linked-list style buffer traversal. Add to current pointer to get next entry. Zero for final entry.
- **FileNameSize**: Byte count, not character count. To get character count: `FileNameSize / sizeof(wchar_t)`
- **FileName**: Variable-length UTF-16 string; the valid length is exactly `FileNameSize` bytes. A trailing NUL may be present as a convenience (and is written by the reference plugin), but callers MUST NOT rely on it.
- **Times**: 64-bit FILETIME format (100-nanosecond intervals since January 1, 1601 UTC)

**Buffer Layout:**
```text
[FileInfo 1][FileInfo 2][FileInfo 3]...
 ^           ^
 |           |
 +-----------+ (NextEntryOffset bytes)
```

**Traversal Pattern:**

Each `FileInfo` structure's `NextEntryOffset` field points to the next entry in the buffer. To traverse:

1. Get the buffer head via `GetBuffer()`
2. Process the current entry
3. If `NextEntryOffset` is 0, you've reached the last entry
4. Otherwise, add `NextEntryOffset` bytes to the current pointer to get the next entry

This linked-list approach allows variable-length entries (since `FileName` is variable length) and matches Windows native directory enumeration APIs (`FILE_FULL_DIR_INFO`).

**Why Not Array-Based Access?**

The buffer is NOT an array of fixed-size structures. Each entry has a variable length due to the `FileName` field. The `Get(index)` convenience method internally traverses using `NextEntryOffset` to find the requested index, making it less efficient for full enumeration compared to direct traversal.

**ABI extension note:**
- Do not change `FileInfo` layout (it is intentionally pinned to the Win32 `FILE_FULL_DIR_INFO` shape).
- If you need additional per-entry fields, add a new interface/method that returns side-band metadata (e.g. via JSON) rather than extending `FileInfo` in-place.

### 4. File Operations (Copy/Move/Delete/Rename)

File operations are exposed as methods on `IFileSystem`.

#### Supporting Types

```cpp
typedef enum FileSystemOperation
{
    FILESYSTEM_COPY = 1,
    FILESYSTEM_MOVE = 2,
    FILESYSTEM_DELETE = 3,
    FILESYSTEM_RENAME = 4,
    FILESYSTEM_CREATE_DIRECTORY = 5,
    FILESYSTEM_TYPE_FORCE_DWORD = 0xffffffff
} FileSystemOperation;

typedef enum FileSystemFlags
{
    FILESYSTEM_FLAG_NONE = 0,
    FILESYSTEM_FLAG_ALLOW_OVERWRITE = 0x1,
    FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY = 0x2,
    FILESYSTEM_FLAG_RECURSIVE = 0x4,
    FILESYSTEM_FLAG_USE_RECYCLE_BIN = 0x8,
    FILESYSTEM_FLAG_CONTINUE_ON_ERROR = 0x10,
    FILESYSTEM_FLAG_FORCE_DWORD = 0xffffffff
} FileSystemFlags;

typedef enum FileSystemLinkPolicy
{
    FILESYSTEM_LINK_PRESERVE = 1,
    FILESYSTEM_LINK_SKIP = 2
} FileSystemLinkPolicy;

typedef enum FileSystemMoveMode
{
    FILESYSTEM_MOVE_DEFAULT = 0,
    FILESYSTEM_MOVE_NATIVE_ONLY = 1
} FileSystemMoveMode;

typedef struct FileSystemOptions
{
    uint32_t sizeBytes; // sizeof(FileSystemOptions)

    // 0 = unlimited (use all available bandwidth).
    // Callbacks receive an in/out FileSystemOptions* so the caller can tweak it on progress updates.
    uint64_t bandwidthLimitBytesPerSecond;

    // 0 = plugin default. Non-zero clamps copy/move fan-out for the whole call, including recursive
    // work a plugin schedules internally under one top-level host item.
    uint32_t copyMoveMaxConcurrency;

    FileSystemLinkPolicy linkPolicy;
    FileSystemMoveMode moveMode;
    uint64_t deadlineTickCount64;
    IFileSystemOperationControl* operationControl;
    void* operationControlCookie;

    // I35 S6: FileSystemTransferTuning flags for engine A/B measurement (0 = the engine's defaults).
    // A provider honors the flags it implements and ignores the others.
    uint32_t transferTuning;
    IFileSystemFileWorkCallback* fileWorkCallback;
    void* fileWorkCookie;
} FileSystemOptions;

typedef struct FileSystemRenamePair
{
    uint32_t sizeBytes; // sizeof(FileSystemRenamePair)

    // Pointers reference NUL-terminated UTF-16 strings stored in a caller-owned arena.
    const wchar_t* sourcePath;
    const wchar_t* newName; // Leaf name only (no path separators).
} FileSystemRenamePair;

typedef struct FileSystemArena
{
    unsigned char* buffer;
    unsigned long capacityBytes;
    unsigned long usedBytes;
} FileSystemArena;
```

**Notes:**
- `destinationPath` for `CopyItem`/`MoveItem`/`RenameItem` is the full target path.
- `CopyItems`/`MoveItems` take a shared `destinationFolder`; each source path is copied/moved to `destinationFolder` + leaf name.
- `destinationFolder` must be non-null and non-empty for `CopyItems`/`MoveItems`.
- `RenameItems` uses `FileSystemRenamePair::newName` as a leaf name only (no path separators).
- If `newName` contains `\\` or `/`, plugins SHOULD return `HRESULT_FROM_WIN32(ERROR_INVALID_NAME)`.
- `destinationPath` is ignored for delete (single/batch).
- For `RenameItems`, callback `destinationPath` values are the full target paths computed from `sourcePath` + `newName`.
- `totalItems`/`totalBytes` may be `0` when unknown.
- Pointer parameters passed to callbacks are only valid for the duration of the callback call.
- For any struct that includes `sizeBytes`, the creator MUST set `sizeBytes = sizeof(StructName)` before passing it across the host↔plugin boundary, and the consumer MUST validate it before reading other fields.
- `transferTuning` carries `FileSystemTransferTuning` flags (`FileSystem.h`). The Local provider honors `NO_TEMPORARY_REMOTE`, `NO_TEMPORARY_LOCAL`, `PREALLOCATE`, `SKIP_ABSENT_BACKUP_STREAMS` and `WRITE_THROUGH_REMOTE`; `DESTINATION_CONCURRENCY` is host-only. They change how bytes reach storage, never a correctness or safety contract, and the host sets the adopted ones per route (`WRITE_THROUGH_REMOTE` on the host bridge's calls; see `FileSystem_FileOperations.md`, "Transfer phases, stalls and throughput tuning").
- Any plugin entry point that accepts `FileSystemOptions*` MUST validate `options->sizeBytes == sizeof(FileSystemOptions)` before reading any later option field. `CopyItem`, `MoveItem`, `CopyItems`, `MoveItems`, `DeleteItem`, `DeleteItems`, `RenameItem`, and `RenameItems` MUST all fail malformed options with `E_INVALIDARG` when `options != nullptr`.
- For this in-repo ABI sweep, `sizeBytes != sizeof(StructName)` is treated as a contract violation and implementations SHOULD fail the call with `E_INVALIDARG`.
- For `[out]` structs (e.g. `FileSystemDirectorySizeResult* result`), the caller MUST initialize `result->sizeBytes` before calling into the plugin.
- `FileSystemOptions::bandwidthLimitBytesPerSecond` applies to data-transfer operations (copy/move) and MAY be ignored for rename/delete.
- `FileSystemOptions::copyMoveMaxConcurrency` applies to copy/move operations and clamps provider-side fan-out, including recursive internal work for a single top-level host item. `0` means plugin/default concurrency.
  For the Local provider in Auto mode, a nonzero host-resolved value is the effective recursive
  budget; the inactive Manual numeric value cannot reduce it. In Manual mode the smaller configured
  and requested limit wins. Null options or a zero value retain plugin/default behavior.
- `FileSystemOptions::moveMode == FILESYSTEM_MOVE_NATIVE_ONLY` is valid only for Move and forbids generic/unqualified fallback. A provider-native conditional server-side strategy may still delete as part of its qualified route; a provider that cannot honor the constraint fails before mutation.
- Every profile advertising `operations.nativeMove: true` MUST accept `FILESYSTEM_MOVE_NATIVE_ONLY`
  in both `MoveItem` and `MoveItems`, reject every unknown `moveMode` with `E_INVALIDARG` before
  provider I/O, and contract-test the exact qualified route. Method existence or the ordinary
  `operations.move` bit is not sufficient evidence.
- S3's conditioned bounded relay is a provider-internal alternative within its pinned-revision
  NativeOnly route. It retains the same exact source-read, publication, and conditional-delete
  authority and is not a host-managed or pathname copy/delete fallback.
- The callback receives an in/out `FileSystemOptions* options` parameter; callers MAY adjust it and plugins SHOULD use the updated values for subsequent work.
- Callback `options` may be `nullptr`; callers must check before writing to it.
- Default options: `options == nullptr` (unlimited bandwidth and default concurrency). If `options` is provided, `bandwidthLimitBytesPerSecond == 0` is treated as unlimited and `copyMoveMaxConcurrency == 0` is treated as plugin/default concurrency.
- If `FILESYSTEM_FLAG_CONTINUE_ON_ERROR` is not set, plugins SHOULD stop at the first failure.
- If any item fails and the operation continues, plugins SHOULD return `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)`.
- If `FILESYSTEM_FLAG_RECURSIVE` is not set and a directory requires recursion, plugins SHOULD return `HRESULT_FROM_WIN32(ERROR_DIR_NOT_EMPTY)`.
- Recursive Move implementations MUST NOT treat children skipped by parser validation as successfully moved. If enumeration drops a malformed child record (for example an empty remote display name), the source parent MUST be considered incomplete, the operation MUST preserve that source parent, and the provider SHOULD report `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)`.
- Provider-side Move implementations that upload or copy data before deleting a source MUST prove the destination object/file is complete before source deletion. For staged remote uploads, the staged object SHOULD be re-statted before promotion and its size MUST match the source size; otherwise the staged object should be cleaned up and the source preserved with `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)`.
- Provider-side delete-after-copy logic MUST use the strongest cheap proof available for that backend before deleting the source: known-size equality at minimum, provider IDs/version tokens when exposed, and object metadata such as ETag/checksum where the provider contract makes those values meaningful. If the provider cannot prove the copied item maps to the planned source/destination identity, the source MUST be preserved.
- A provider that lacks atomic no-replace publication MUST set the affected `operations.copy`, `operations.move`, and `operations.rename` fields to false. Its corresponding direct no-overwrite methods MUST reject with `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)` before endpoint commands, while any explicitly overwrite-authorized compatibility path remains non-advertised and does not weaken the capability contract.
- Recovery after publication MUST NOT delete, replace, or restore a destination by pathname unless the provider can prove immutable ownership of that exact object/revision. When that identity is unavailable, preserve the current destination, source, rollback/staging artifacts, and any concurrent directory children; report partial-state truth (normally `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)`) and expose cleanup debt rather than pretending rollback succeeded.
- A provider with post-publication cleanup must keep primary mutation, cleanup, and
  source-deletion outcomes distinct. A committed primary plus cleanup-only debt remains
  operation/item success; a failed primary retains that failure even when cleanup also
  fails; and a post-publication source-delete failure remains a partial result. Batch or
  recursive workers MUST aggregate cleanup debt thread-safely and expose it once per
  public operation through content-free telemetry and user guidance. Observation MUST
  NOT leak endpoint, path, identity, credential, payload, or randomized-artifact text.
- S3 Copy/Move and Microsoft Drive Move MUST pass their existing committed-primary cleanup result
  through `FileSystemItemCompleted`. A committed primary reports `outcomeKnown == TRUE`,
  `mutationCommitted == TRUE`, Copy source presence `TRUE` or Move source presence `FALSE`, and
  `ownedStageDisposition == Retained` when backup cleanup failed. Cleanup-only failure does not
  replace the successful item HRESULT. The host emits one independent localized cleanup-debt warning.

**Arena Pattern (Required):**
- All pointer fields in `FileSystemRenamePair`, plus all string pointer parameters passed via `IFileSystemCallback`, MUST reference memory inside a `FileSystemArena`.
- Arena strings are UTF-16 and NUL-terminated.
- Arrays of `FileSystemRenamePair` and arrays passed to `CopyItems`/`MoveItems`/`DeleteItems` MUST be allocated from the same arena as their referenced strings to allow a single free/reset.
- Input arenas are owned by the caller and must remain valid for the full duration of the operation.
- Callback arenas are owned by the plugin and must remain valid until the callback returns (callers must copy if they need to persist values).
- Search query strings are caller-owned UTF-16 strings and only need to remain valid for the duration of `Search(...)`.
- Search match and progress strings are plugin-owned UTF-16 strings and only need to remain valid until the corresponding callback returns.
- Search payload strings are not required to come from `FileSystemArena`.

#### IFileSystemCallback Interface

```cpp
// Host callback for file operation progress.
// Notes:
// - This is NOT a COM interface (no IUnknown inheritance); lifetime is managed by the host.
// - The cookie is provided by the host at call time and must be passed back verbatim by the plugin.
// - progressStreamId identifies a concurrent progress stream (e.g. a worker) and must be stable per stream.
enum class FileSystemIssueAction : uint8_t
{
    None = 0,
    Overwrite,
    ReplaceReadOnly,
    ReplaceLink,
    PermanentDelete,
    Retry,
    KeepBoth,
    Skip,
    Cancel,
};

enum class FileSystemOwnedStageDisposition : uint32_t
{
    NotApplicable = 0,
    NotCreated,
    Removed,
    Published,
    Retained,
    Unknown,
    RetainedIncomplete,
};

// Versioned per-item mutation truth. Providers initialize every field even when status failed.
// A null pointer is permitted only when the provider cannot expose mutation truth; the host then
// treats destructive recovery or escalation as indeterminate and fails closed.
struct FileSystemItemMutationResult
{
    uint32_t sizeBytes; // sizeof(FileSystemItemMutationResult)
    BOOL outcomeKnown;
    BOOL mutationCommitted;
    BOOL originalStillPresent;
    FileSystemOwnedStageDisposition ownedStageDisposition;
    // V3 suffix: metadata the provider itself transferred while producing this item (a
    // provider-native Copy). FileSystemMetadataFeature masks OR-ed over every object under the
    // item, with the FileSystemMetadataTransferResult meanings; all zero when it transferred none.
    uint32_t metadataLostFeatures;
    uint32_t metadataChangedFeatures;
    uint32_t metadataInformationalFeatures;
    uint32_t metadataInformationalObjectCount;
    HRESULT metadataFirstFailure;
};

interface __declspec(novtable) IFileSystemCallback
{
    // Progress updates. Return E_ABORT or HRESULT_FROM_WIN32(ERROR_CANCELLED) to cancel.
    // The host may update FileSystemOptions during this callback.
    // options may be nullptr; callers must check before writing to it.
    virtual HRESULT STDMETHODCALLTYPE FileSystemProgress(
        FileSystemOperation operationType,
        unsigned long totalItems,
        unsigned long completedItems,
        uint64_t totalBytes,
        uint64_t completedBytes,
        const wchar_t* currentSourcePath,
        const wchar_t* currentDestinationPath,
        uint64_t currentItemTotalBytes,
        uint64_t currentItemCompletedBytes,
        FileSystemOptions* options,
        uint64_t progressStreamId,
        void* cookie
    ) noexcept = 0;

    // Per-item completion callback (success or failure). mutationResult is valid only for the
    // callback duration and is copied by a host that needs it.
    // options may be nullptr; callers must check before writing to it.
    virtual HRESULT STDMETHODCALLTYPE FileSystemItemCompleted(
        FileSystemOperation operationType,
        unsigned long itemIndex,
        const wchar_t* sourcePath,
        const wchar_t* destinationPath,
        HRESULT status,
        const FileSystemItemMutationResult* mutationResult,
        FileSystemOptions* options,
        void* cookie
    ) noexcept = 0;

    // Called by the plugin to check for cancellation.
    virtual HRESULT STDMETHODCALLTYPE FileSystemShouldCancel(BOOL* pCancel, void* cookie) noexcept = 0;

    // Called by the plugin when an operation hits a conflict/issue that requires a user decision.
    // action and expectedDestination must be non-null and initialized on every return path.
    // A destructive action returns the exact no-follow destination authority captured before the
    // prompt; non-destructive actions return null.
    virtual HRESULT STDMETHODCALLTYPE FileSystemIssue(
        FileSystemOperation operationType,
        const wchar_t* sourcePath,
        const wchar_t* destinationPath,
        HRESULT status,
        FileSystemIssueAction* action,
        IFileSystemBoundObject** expectedDestination,
        FileSystemOptions* options,
        void* cookie
    ) noexcept = 0;
};
```

The original prefix ending before `ownedStageDisposition` remains an accepted v1 record, and the
prefix ending before the metadata suffix (`FILESYSTEM_ITEM_MUTATION_RESULT_V2_SIZE`) an accepted v2
record; the full size advertises the appended metadata suffix (I35 S1b). A provider-native Copy reports
through that suffix every metadata class it transferred itself, so the host classifies native and
bridge transfers alike (`FileSystem_FileOperations.md` "Metadata consequences"); a provider that
transferred nothing leaves it zero. `sizeBytes` is validated against one of those explicit
versions before any result field is read. Boolean fields must be canonical `TRUE` or
`FALSE`; malformed records are contract violations. Consumers retain receipts through
`FileSystemRouteContract::SnapshotItemMutationResult`, which validates the prefix and
copies only advertised, understood fields while the provider buffer remains alive.
A V1 receipt may occupy exactly its 16-byte prefix; never assign the complete current
structure from that pointer. Missing stage information stays `NotApplicable`; future
suffixes are ignored and the snapshot advertises only its understood size. The host
rejects malformed completions with `E_INVALIDARG` and replaces earlier receipt truth
with unknown, even if the provider ignores that callback return. A missing completion
receipt clears earlier proof rather than inheriting a child or attempt's outcome.
`C0_MutationReceiptPrefixBoundary` exercises the actual host callback with an
inaccessible page directly after the V1 prefix and unsupported size headers.
`outcomeKnown == FALSE` means the other two
fields cannot authorize cleanup. A known non-commit normally reports `mutationCommitted == FALSE`
and `originalStillPresent == TRUE`; a known committed removal reports `TRUE/FALSE`. Providers must
not infer these facts from a later pathname probe. The Local Recycle implementation derives them
from the shell operation's per-item completion callback. If the shell does not supply a terminal
per-item outcome, it reports unknown rather than guessing. This record does not replace the typed
operation result axes; it supplies mutation authority for host-side recovery decisions.
`ownedStageDisposition` is independent of final mutation truth. `Retained`, `Unknown`, and
`RetainedIncomplete` identify possible provider-created artifacts, block automatic retry/destructive
cleanup, and do not turn a proven final non-commit into unknown final publication. `Retained` is
known cleanup debt and does not by itself make a committed primary Indeterminate; `Unknown` and
`RetainedIncomplete` do.
`RetainedIncomplete` means the provider knows its exact created object still exists and knows it does
not contain the complete requested payload; it is not an alias for ordinary intentional retention.

Local Permanent Delete is synchronous and handle-bound. Before the selected root itself is removed,
cancellation, open/sharing failure, and a recursive partial child failure are known non-commits for
that root (`TRUE/FALSE/TRUE`). A successful root removal is `TRUE/TRUE/FALSE`. The host therefore
distinguishes an explicit child Skip from an unexpected recursive partial failure: the former is a
neutral `Skipped` top-level result, while the latter is `Failed` with the selected root Retained.
For a recursive Local root, `DeleteIfUnchanged` accepts only `RECURSIVE` and `CONTINUE_ON_ERROR` as
execution modifiers. Continue-on-error remains inside the retained root authority: it deletes
unrelated children, returns `ERROR_PARTIAL_COPY` when a child cannot be removed, and never converts
that partial walk into a committed removal of the selected root.
Recycle keeps unknown as its initial result and replaces it only from shell per-item completion.

A provider-native Delete or Native Move that returns success without a valid
`FileSystemMutationReceipt` supplies no destructive mutation truth. The host must classify the
item as Indeterminate/`ERROR_IO_INCOMPLETE` before any generic success mapping. It must not infer
source removal or destination publication from `S_OK`, a later pathname probe, or a true
capability bit.

`Overwrite`, `ReplaceReadOnly`, and `ReplaceLink` are executable receipts only when
`expectedDestination` is non-null. The provider consumes that exact authority once through
`PublishAs` or `RenameIfUnchanged`; it never converts the receipt into a call-wide overwrite flag,
reopens the pathname as authority, or applies it to a descendant. A provider that cannot consume
the exact authority must not receive or expose those actions. `ReplaceLink` authorizes replacement
of the exact no-follow destination link object and never its target. `KeepBoth` asks the provider to retry the currently reported colliding item with a
collision-safe sibling name in that item's parent; it is not permission to rename or recopy the
selected top-level root. A provider must not return success for either action unless it implements
the corresponding exact operation. The built-in Local recursive Copy route implements child-level
`KeepBoth` with the shared sibling-name algorithm. For an absent regular-file destination it writes
the exclusively created final leaf while retaining that exact bound object for commit or abort;
overwrite continues through identity-owned staged replacement. Under Preserve, Local records only
actual child renames in a bounded sparse map and defers every file-symlink/directory-symlink/junction
publication until traversal has finalized those names. It then
rebuilds each link from a no-follow semantic payload; raw `COPY_FILE_COPY_SYMLINK` text is not a
meaning-preservation substitute. Deferred records plus sparse paths are capped by the shared
4,096-entry/16-MiB traversal ceilings, and a bound failure stops instead of guessing a target. The
host does not send `KeepBoth` to in-tree providers that cannot execute it; their supported top-level
retry remains host-owned.

The Local absent-name regular-file route retains the same `IFileSystemBoundObject` returned by
`CreateExclusiveWriter(finalPath)` through pre-content metadata, bounded content transfer, commit,
and post-content metadata. Failure invokes `AbortOwnedObject` on that object and never performs
pathname cleanup. The single exact Local abort uses a cleanup-only options snapshot so primary
Cancel/deadline state cannot revoke already-proved authority; this exception is confined to the
direct-final route and does not redefine other owned-stage compensation. Exact removal reports
`Removed`; a known surviving partial reports
`RetainedIncomplete` plus `ERROR_IO_INCOMPLETE`; an outcome that cannot be reconciled reports
`Unknown`. Successful direct-final Copy reports `Published`. This contract does not change the
overwrite, directory, reparse-object, Move, or non-Local provider routes.

#### Arena Helpers (C++ only)

```cpp
HRESULT InitializeFileSystemArena(FileSystemArena* arena, unsigned long capacityBytes) noexcept;
void DestroyFileSystemArena(FileSystemArena* arena) noexcept;
void* AllocateFromFileSystemArena(FileSystemArena* arena, unsigned long sizeBytes, unsigned long alignment) noexcept;

HRESULT BuildFileSystemPathListArenaFromFilesInformation(
    const wchar_t* sourceRoot,
    IFilesInformation* filesInformation,
    FileSystemArena* arena,
    const wchar_t*** outPaths,
    unsigned long* outCount) noexcept;

class FileSystemArenaOwner final
{
public:
    FileSystemArenaOwner() noexcept = default;
    ~FileSystemArenaOwner() noexcept;
    FileSystemArenaOwner(const FileSystemArenaOwner&) = delete;
    FileSystemArenaOwner& operator=(const FileSystemArenaOwner&) = delete;
    FileSystemArenaOwner(FileSystemArenaOwner&& other) noexcept;
    FileSystemArenaOwner& operator=(FileSystemArenaOwner&& other) noexcept;

    FileSystemArena* Get() noexcept;
    const FileSystemArena* Get() const noexcept;
    void Reset() noexcept;
    HRESULT Initialize(unsigned long capacityBytes) noexcept;

    HRESULT BuildPathListFromFilesInformation(
        const wchar_t* sourceRoot,
        IFilesInformation* filesInformation,
        const wchar_t*** outPaths,
        unsigned long* outCount) noexcept;
};
```

**Behavior:**
- `BuildFileSystemPathListArenaFromFilesInformation` builds a single arena that contains the path array and NUL-terminated full paths for every entry in `filesInformation`.
- The caller owns `arena` and must destroy it when finished.
- `FileSystemArenaOwner` is an RAII wrapper that destroys its arena on scope exit.

**Cancellation Contract:**
- If `ShouldCancel` returns `TRUE`, the plugin MUST stop as soon as practical and return `HRESULT_FROM_WIN32(ERROR_CANCELLED)`.
- If `OnProgress` or `OnItemCompleted` returns `E_ABORT` or `HRESULT_FROM_WIN32(ERROR_CANCELLED)`, the plugin MUST treat it as a cancellation request.

**Operational Notes:**
- All operations are synchronous. The host should invoke them on a worker thread.
- `callback` may be `nullptr` (default: no progress/cancel callbacks).
- `options` may be `nullptr` (default: unlimited bandwidth).
- Unsupported flags for a given operation SHOULD return `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)`; irrelevant flags MAY be ignored.
- `RenameItems` uses `FileSystemRenamePair::newName` (leaf name only); `RenameItem` still requires a full `destinationPath`.

### 5. Search

Search is exposed via an optional `IFileSystemSearch` interface, obtained via `QueryInterface` on `IFileSystem`.

If a plugin does not expose `IFileSystemSearch`:
- the host treats native search as unavailable,
- the host may still provide a scan fallback using `IFileSystem::ReadDirectoryInfo`,
- content fallback additionally requires `IFileSystemIO::CreateFileReader`.

If a plugin exposes `IFileSystemSearch` but cannot satisfy an indexed or content request with its preferred backend:
- it should fall back to a slower path when possible,
- it should report that degradation through `FileSystemSearchProgress::warningFlags`.

#### Supporting Types

```cpp
enum FileSystemSearchFlags : uint32_t
{
    FILESYSTEM_SEARCH_NONE                = 0,
    FILESYSTEM_SEARCH_RECURSIVE           = 0x1,
    FILESYSTEM_SEARCH_INCLUDE_FILES       = 0x2,
    FILESYSTEM_SEARCH_INCLUDE_DIRECTORIES = 0x4,
    FILESYSTEM_SEARCH_FOLLOW_SYMLINKS     = 0x8,
    FILESYSTEM_SEARCH_MATCH_CASE_NAME     = 0x10,
    FILESYSTEM_SEARCH_MATCH_CASE_CONTENT  = 0x20,
    FILESYSTEM_SEARCH_WANT_SNIPPETS       = 0x40,
    FILESYSTEM_SEARCH_PREFER_INDEX        = 0x80,
    FILESYSTEM_SEARCH_FORCE_SCAN          = 0x100,
};

enum FileSystemSearchNameMode : uint32_t
{
    FILESYSTEM_SEARCH_NAME_DISABLED = 0,
    FILESYSTEM_SEARCH_NAME_WILDCARD = 1,
    FILESYSTEM_SEARCH_NAME_LITERAL  = 2,
    FILESYSTEM_SEARCH_NAME_REGEX    = 3,
};

enum FileSystemSearchContentMode : uint32_t
{
    FILESYSTEM_SEARCH_CONTENT_DISABLED     = 0,
    FILESYSTEM_SEARCH_CONTENT_TEXT_LITERAL = 1,
    FILESYSTEM_SEARCH_CONTENT_TEXT_REGEX   = 2,
};

enum FileSystemSearchBackend : uint32_t
{
    FILESYSTEM_SEARCH_BACKEND_UNKNOWN = 0,
    FILESYSTEM_SEARCH_BACKEND_SCAN    = 1,
    FILESYSTEM_SEARCH_BACKEND_INDEX   = 2,
    FILESYSTEM_SEARCH_BACKEND_SERVICE = 3,
};

enum FileSystemSearchMatchSource : uint32_t
{
    FILESYSTEM_SEARCH_MATCH_SOURCE_NONE    = 0,
    FILESYSTEM_SEARCH_MATCH_SOURCE_NAME    = 0x1,
    FILESYSTEM_SEARCH_MATCH_SOURCE_CONTENT = 0x2,
};

enum FileSystemSearchWarningFlags : uint32_t
{
    FILESYSTEM_SEARCH_WARNING_NONE                  = 0,
    FILESYSTEM_SEARCH_WARNING_DEGRADED_NO_INDEX     = 0x1,
    FILESYSTEM_SEARCH_WARNING_DEGRADED_NO_CONTENT   = 0x2,
    FILESYSTEM_SEARCH_WARNING_ACCESS_DENIED_SKIPPED = 0x4,
    FILESYSTEM_SEARCH_WARNING_OVERFLOW              = 0x8,
    FILESYSTEM_SEARCH_WARNING_SERVICE_UNAVAILABLE   = 0x10,
    FILESYSTEM_SEARCH_WARNING_REGEX_REJECTED        = 0x20,
    FILESYSTEM_SEARCH_WARNING_SERVICE_ROOT_REJECTED = 0x40,
    FILESYSTEM_SEARCH_WARNING_REGEX_INCOMPLETE      = 0x80,
};

enum FileSystemSearchPhase : uint32_t
{
    FILESYSTEM_SEARCH_PHASE_INITIALIZING = 0,
    FILESYSTEM_SEARCH_PHASE_ENUMERATING  = 1,
    FILESYSTEM_SEARCH_PHASE_INDEX_LOOKUP = 2,
    FILESYSTEM_SEARCH_PHASE_CONTENT_SCAN = 3,
    FILESYSTEM_SEARCH_PHASE_COMPLETED    = 4,
};

struct FileSystemSearchQuery
{
    uint32_t sizeBytes; // Must equal sizeof(FileSystemSearchQuery)

    const wchar_t* rootPath;
    const wchar_t* namePattern;
    const wchar_t* contentPattern;
    FileSystemSearchFlags flags;
    FileSystemSearchNameMode nameMode;
    FileSystemSearchContentMode contentMode;
    uint64_t maxResults;             // 0 = unlimited
    uint64_t maxContentBytesPerFile; // 0 = plugin default
    uint32_t maxSnippetCharacters;   // 0 = plugin default
    uint32_t reserved;
};

struct FileSystemSearchMatch
{
    uint32_t sizeBytes; // Must equal sizeof(FileSystemSearchMatch)

    const wchar_t* fullPath;
    unsigned long fullPathSize;
    const wchar_t* relativePath;
    unsigned long relativePathSize;
    const wchar_t* displayName;
    unsigned long displayNameSize;
    const wchar_t* previewText;
    unsigned long previewTextSize;
    unsigned long fileAttributes;
    __int64 creationTime;
    __int64 lastAccessTime;
    __int64 lastWriteTime;
    __int64 changeTime;
    __int64 endOfFile;
    __int64 allocationSize;
    uint32_t matchedBy;
    uint64_t contentMatchByteOffset;
    uint32_t contentMatchByteLength;
    uint32_t reserved;
};

struct FileSystemSearchProgress
{
    uint32_t sizeBytes; // Must equal sizeof(FileSystemSearchProgress)

    FileSystemSearchPhase phase;
    FileSystemSearchBackend backend;
    uint32_t warningFlags;
    HRESULT statusHint;
    uint64_t scannedDirectories;
    uint64_t scannedFiles;
    uint64_t candidateFiles;
    uint64_t matchedEntries;
    const wchar_t* currentPath;
    unsigned long currentPathSize;
};
```

**Search Notes:**
- `sizeBytes` is frozen with exact-match validation in the current ABI: callers must pass `sizeof(...)` and implementations must reject mismatches with `E_INVALIDARG`.
- At least one of `nameMode` or `contentMode` must be enabled.
- If both `nameMode` and `contentMode` are enabled, a result must satisfy both.
- `namePattern` is required unless `nameMode == FILESYSTEM_SEARCH_NAME_DISABLED`.
- `contentPattern` is required unless `contentMode == FILESYSTEM_SEARCH_CONTENT_DISABLED`.
- `maxResults` of `0` means unlimited.
- `maxContentBytesPerFile` of `0` means the plugin default. The current built-in `file` plugin default is `64 MiB`.
- `maxSnippetCharacters` of `0` means the plugin default. The current built-in `file` plugin default is `160` UTF-16 code units.
- `FILESYSTEM_SEARCH_WANT_SNIPPETS` is a hint, not a guarantee.
- `FILESYSTEM_SEARCH_PREFER_INDEX` is a hint. Implementations may fall back to scan and should report `FILESYSTEM_SEARCH_WARNING_DEGRADED_NO_INDEX` when they do.
- An implementation whose regex engine gives up on a name or content at its complexity/stack limit MUST report `FILESYSTEM_SEARCH_WARNING_REGEX_INCOMPLETE` in progress and final stats rather than treat the item as a silent non-match. The item stays out of the results, the search status stays successful, and the item MUST NOT be retried with a more expensive engine. `Specs/Core/Core_Search.md` defines the full warning-flag semantics.
- `FILESYSTEM_SEARCH_FORCE_SCAN` is a host override for multi-backend implementations. It takes precedence over `FILESYSTEM_SEARCH_PREFER_INDEX` and backend auto-selection and should route to live scan without service/index lookup when scan is supported.
- Recursive implementations MUST traverse child directories when `FILESYSTEM_SEARCH_RECURSIVE` is set even if the child directory's own name does not match `namePattern`; name matching controls result emission, not whether descendants are reachable.
- `fullPathSize`, `relativePathSize`, `displayNameSize`, `previewTextSize`, and `currentPathSize` are in bytes (not characters).

#### IFileSystemSearchCallback Interface

```cpp
// Host callback for file system search results.
// Notes:
// - This is NOT a COM interface (no IUnknown inheritance); lifetime is managed by the host.
// - The cookie is provided by the host at call time and must be passed back verbatim by the plugin.
interface __declspec(novtable) IFileSystemSearchCallback
{
    // Called for every match. Returning E_ABORT or HRESULT_FROM_WIN32(ERROR_CANCELLED)
    // requests cancellation; Search must then return HRESULT_FROM_WIN32(ERROR_CANCELLED).
    virtual HRESULT STDMETHODCALLTYPE FileSystemSearchMatch(
        const FileSystemSearchMatch* match,
        void* cookie
    ) noexcept = 0;

    // Periodic progress updates. currentPath may be nullptr on final completion updates.
    virtual HRESULT STDMETHODCALLTYPE FileSystemSearchProgress(
        const FileSystemSearchProgress* progress,
        void* cookie
    ) noexcept = 0;

    // Called by the plugin to check for cancellation.
    virtual HRESULT STDMETHODCALLTYPE FileSystemSearchShouldCancel(BOOL* pCancel, void* cookie) noexcept = 0;
};
```

#### IFileSystemSearch Interface

**UUID:** `{00417f3e-f0f5-4add-8dea-4407d5169ef6}`

```cpp
interface __declspec(uuid("00417f3e-f0f5-4add-8dea-4407d5169ef6"))
         __declspec(novtable)
         IFileSystemSearch : public IUnknown
{
    // Synchronous search. Results are delivered via callback.
    virtual HRESULT STDMETHODCALLTYPE Search(
        const FileSystemSearchQuery* query,
        IFileSystemSearchCallback* callback,
        void* cookie
    ) noexcept = 0;
};
```

**Search Contract:**
- `Search` is synchronous; the host should invoke it on a worker thread.
- The host MUST set `query->sizeBytes == sizeof(FileSystemSearchQuery)` before calling `Search`; plugins MUST reject mismatches with `E_INVALIDARG`.
- Plugins MUST set `match->sizeBytes == sizeof(FileSystemSearchMatch)` and `progress->sizeBytes == sizeof(FileSystemSearchProgress)` before invoking callbacks.
- All callback pointers are only valid for the duration of the call; the host must copy strings if needed.
- If `FileSystemSearchShouldCancel` sets `*pCancel = TRUE`, or a callback returns `E_ABORT`/`HRESULT_FROM_WIN32(ERROR_CANCELLED)`, the plugin MUST stop and return `HRESULT_FROM_WIN32(ERROR_CANCELLED)`.

#### Search capabilities JSON

`IFileSystemPathCapabilities2::GetPathCapabilities()` may expose:

```json
{
  "search": {
    "version": 1,
    "name": true,
    "content": true,
    "indexed": true,
    "serviceBacked": true,
    "supportsRegex": true,
    "supportsSnippets": true,
    "preferredBackend": "service"
  }
}
```

Semantics:
- `name`: native name/path search exists.
- `content`: native content search exists.
- `indexed`: the plugin can answer name/path queries from an index.
- `serviceBacked`: the plugin can use an out-of-process service backend.
- `supportsRegex`: regex is accepted in enabled query modes.
- `supportsSnippets`: `previewText` may be populated.
- `preferredBackend`: one of `scan`, `index`, or `service`.

If `search` is absent, the host assumes native search is unavailable and falls back only when the required base interfaces exist.


## Implementation Details

### Plugin Implementation Requirements

Plugins must implement the `IFileSystem` interface and provide concrete implementations for all methods. Unsupported operations MUST return `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)`. The reference implementation in `Plugins/FileSystem/` demonstrates the pattern.

**Core Requirements:**
- Implement `IUnknown` reference counting properly
- Return appropriate HRESULTs for all error conditions
- Ensure thread-safety if plugin will be called from multiple threads
- Handle Unicode paths correctly (UTF-16)
- Follow RAII principles for resource management
- For operations/search, honor cancellation requests and do not invoke callbacks after returning

### Plugin Discovery and Loading

**Current Implementation:** RedSalamander discovers and manages file system plugins via `RedSalamander/FileSystemPluginManager.*`:
- **Embedded**: `Plugins\\FileSystem.dll` next to `RedSalamander.exe`
- **Optional**: `Plugins\\*.dll` next to the executable (DLLs without `RedSalamanderCreate` are ignored)
- **Custom**: absolute plugin paths from user settings (`plugins.customPluginPaths[]`); plugins are referenced in place (no copying)
- Plugins must expose **both** a unique long ID (`builtin/...` or `user/...`) and a unique short ID (navigation scheme). Conflicts are logged and the plugin is skipped/unloaded.
- Discovery is a startup health gate: if the manager finishes with zero **loadable** file-system plugins, it MUST log an error and return `HRESULT_FROM_WIN32(ERROR_NOT_FOUND)` instead of silently succeeding with an empty plugin set.
- Host callers that need a plugin entry by long ID MUST use the manager's case-insensitive
  `FindPluginById(std::wstring_view) const` lookup rather than scanning `GetPlugins()`. It is a UI-thread API; the
  returned pointer is a non-owning lease valid only until the next manager mutation (refresh, enable/disable,
  add, or remove) and MUST NOT be retained across such a mutation.
- DLLs missing the `RedSalamanderCreate` export are not shown in the plugin list.
- The **Plugins** top-level menu sits between **File** and **View** and contains a `Manage Plugins...` entry plus a pane-specific dynamic list.
- The Plugin Manager dialog lists plugins grouped as Embedded / Optional / Custom, with columns **Plugin** and **Short Id**, and action buttons stacked vertically (`Add...`, `Remove...`, `Configure...`, `Test`, `Test All`, `About`, `Close`).
- The `Remove...` button toggles **Disable/Enable** for embedded/optional plugins; for custom plugins it removes the plugin from settings (and its configuration).
- The configuration dialog renders descriptions from the JSON schema and shows defaults/min/max under each control using the current theme colors.

The host loads each plugin to query `IInformations` metadata/configuration, applies configuration from settings, and persists configuration on shutdown when `SomethingToSave()` returns `TRUE`.

**Loading Pattern:**
```cpp
// Load plugin DLL from the Plugins directory next to the executable (no PATH fallback).
#include <filesystem>
#include <wil/resource.h>
#include <wil/win32_helpers.h>

wil::unique_cotaskmem_string modulePath;
THROW_IF_FAILED(wil::GetModuleFileNameW<wil::unique_cotaskmem_string>(nullptr, modulePath));

const std::filesystem::path exeDir = std::filesystem::path(modulePath.get()).parent_path();
const std::filesystem::path pluginPath = exeDir / L"Plugins" / L"FileSystem.dll";

wil::unique_hmodule plugin(LoadLibraryW(pluginPath.c_str()));
THROW_LAST_ERROR_IF(!plugin);

auto createFunc = reinterpret_cast<decltype(&RedSalamanderCreate)>(GetProcAddress(plugin.get(), "RedSalamanderCreate"));
if (! createFunc)
{
    DWORD lastError = GetLastError();
    if (lastError == ERROR_SUCCESS)
    {
        lastError = ERROR_PROC_NOT_FOUND;
    }
    entry.loadError = L"Missing export RedSalamanderCreate.";
    return HRESULT_FROM_WIN32(lastError);
}

wil::com_ptr<IFileSystem> fs;
FactoryOptions opts{DEBUG_LEVEL_INFORMATION};
THROW_IF_FAILED(createFunc(__uuidof(IFileSystem), &opts, fs.put_void()));
```

### Reference Implementation (FileSystem.dll)

The `Plugins/FileSystem/` project provides a local file system implementation using Windows native APIs:

**Architecture:**
- `FileSystem` class: Implements `IFileSystem` using native batched directory enumeration when possible:
  - Local volumes: `NtQueryDirectoryFile(FileFullDirectoryInformation)` (fast path)
  - Fallback: `GetFileInformationByHandleEx(FileFullDirectory*Info)`
  - Network/UNC/WSL paths: `FindFirstFileExW`/`FindNextFileW` (compatibility path)
  - UNC server roots (`\\server\`): `NetShareEnum` to list shares as directories
- `FilesInformation` class: Implements `IFilesInformation` with a contiguous `std::vector<std::byte>` backing buffer
- `Factory.cpp`: Exports `RedSalamanderCreate` factory function
- Memory management: Buffer capacity grows progressively for large directories; host never frees the buffer pointer (owned by the COM object)

**Status:** The built-in local filesystem plugin (`Plugins/FileSystem/`) implements directory enumeration, directory watch, file operations (Copy/Move/Delete/Rename), and native `IFileSystemSearch` for name and text-content search. Local search prefers the Windows search service backend when available, then the shared local index core, then the scan backend.

**Local search notes:**
- Indexed local search supports NTFS and ReFS roots.
- FAT, exFAT, UNC, WSL, and unsupported roots degrade to scan.
- Service and index backends return candidate paths and metadata; v1 file-content matching remains client-side.
- Backend degradation is surfaced through `FileSystemSearchProgress::warningFlags`.

**Key Implementation Details:**
```cpp
class FileSystem : public IFileSystem {
    HRESULT ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppInfo) override {
        // Normalize to an absolute path and apply \\?\ or \\?\UNC\ prefix for long paths.
        // Enumerate using NtQueryDirectoryFile / GetFileInformationByHandleEx when possible, otherwise FindFirstFileEx / FindNextFile.
        // Special case: "\\\\server\\" enumerates SMB shares via NetShareEnum.
        // Build FileInfo entries into a contiguous buffer (NextEntryOffset chain).
        // Progressive buffer growth: 512KB → 2MB → 8MB → 32MB → ... → 512MB (soft cap), with a hard-cap fallback (currently 2GB).
        // Returns HRESULT_FROM_WIN32(ERROR_INSUFFICIENT_BUFFER) if directory exceeds max capacity.
    }
};

class FilesInformation : public IFilesInformation {
    std::vector<std::byte> _buffer;  // Owns the data
    unsigned long _count = 0;
    unsigned long _usedBytes = 0;
    
    HRESULT GetBuffer(FileInfo** ppInfo) override {
        // Read-only: does not mutate count/usage state
        if (_count == 0 || _usedBytes == 0) {
            *ppInfo = nullptr;
            return S_OK;
        }
        *ppInfo = reinterpret_cast<FileInfo*>(_buffer.data());
        return S_OK;
    }

private:
    // Plugin-only writer API (not exposed to host): resets state and writes entries during ReadDirectoryInfo().
};
```

**FileInfo field behavior (reference plugin):**
- `FileNameSize` is set to `wcslen(cFileName) * sizeof(wchar_t)` and a trailing NUL is written (not counted in `FileNameSize`).
- `CreationTime`/`LastAccessTime`/`LastWriteTime` come from file enumeration (FILETIME → int64).
- `ChangeTime` uses the native directory enumeration change-time when available; otherwise it is set to `LastWriteTime`.
- `EndOfFile` is derived from file enumeration; `AllocationSize` uses native allocation size when available, otherwise it is set equal to `EndOfFile`.
- `FileIndex` uses the native file index when available; `EaSize` is set to 0.

**File Traversal:**
The implementation uses linked-list style traversal via `NextEntryOffset`:
```cpp
FileInfo* current = /* from GetBuffer() */;
while (current) {
    // Process current entry
    const size_t nameChars = static_cast<size_t>(current->FileNameSize) / sizeof(wchar_t);
    const std::wstring_view name(current->FileName, nameChars);
    ProcessFile(name, current->EndOfFile);
    
    // Move to next entry
    if (current->NextEntryOffset == 0)
        break;  // Last entry
    current = reinterpret_cast<FileInfo*>(
        reinterpret_cast<uint8_t*>(current) + current->NextEntryOffset
    );
}
```

### Dummy Implementation (FileSystemDummy.dll)

The `Plugins/FileSystemDummy/` project provides a deterministic in-memory file system used for UI and plugin-contract testing.

**Behavior:**
- Deterministic procedural generation driven by `seed` (and `maxChildrenPerDirectory`); enumeration order does not affect the generated structure.
- Path traversal generates intermediate directory contents on-demand, so operations do not require enumerating parent folders first.
- Generated names include ASCII, Latin diacritics, emoji, and non-Latin scripts (Japanese, Arabic, Thai, Korean).
- Recursive copy/move into an existing directory is atomic with respect to policy validation: the provider
  preflights the complete merge for type collisions, overwrite permission, and read-only replacement before
  moving or cloning the first child. A late collision therefore leaves both source and destination unchanged.
- Recursive delete applies read-only policy to every materialized descendant before removing the root. An
  unmaterialized synthetic subtree with possible read-only descendants fails closed unless
  `ALLOW_REPLACE_READONLY` is explicit; it is never deleted under an unproven descendant policy.
- Optional latency simulation (`latencyMs`) to model slow file systems:
  - Adds delay per `GetAttributes` call.
  - Adds delay per directory entry returned by `ReadDirectoryInfo`.

**Configuration keys (schema-provided):**
- `maxChildrenPerDirectory` (0..20000)
- `maxDepth` (0..1024, `0` = unlimited)
- `seed` (0 = random per run)
- `latencyMs` (0..1000)
- `virtualSpeedLimit` (string, `0` = unlimited; examples: `3KB`, `4MB`)

### Built-in File System Status (2026-03-07)

| Plugin | Plugin IDs / short IDs | Mutating operations | Watch mode | v1 external change coverage | Dependency behavior | Verification |
| --- | --- | --- | --- | --- | --- | --- |
| Local file system | `builtin/file-system` / `file` | Copy, move, delete, rename, read, write, create directory | Native Win32-backed `IFileSystemDirectoryWatch` | Local external changes and in-app mutations | Acts as the source of backing-path invalidation for mounted contexts | `Phase7_CacheBorrowNoWatchInvalidation`, `Phase7_CrossPaneVisibleRefreshLocal`, `Phase7_CrossPaneRelocateLocal` |
| Dummy file system | `builtin/file-system-dummy` / implementation-specific short ID (currently `fk`) | Copy, move, read, write, create directory (Delete, Rename, and Recycle are deliberately not advertised: the provider has no receipt-bearing implementation for them, so the host rejects them before mutation) | Native plugin watch | Deterministic plugin-generated changes and in-app mutations | None | `Phase7_CrossPaneVisibleRefreshDummy` (host-routed same-provider Copy) |
| 7z mount | `builtin/file-system-7z` / `7z` | Read-only | No direct watch interface | None directly; updated through local backing-path impacts | Backing archive rename retargets; delete exits mount | `Phase15_FileSystem7zMountPathImpact` |
| FTP | `builtin/file-system-ftp` / `ftp` | Copy, move, delete, rename, read, write, create directory | Synthetic `IFileSystemDirectoryWatch` | Successful RedSalamander/plugin-initiated mutations affecting watched folders | None | `Phase16_RemoteWatchContractExposure` plus gated remote phases |
| SFTP | `builtin/file-system-sftp` / `sftp` | Copy, move, delete, rename, read, write, create directory | Synthetic `IFileSystemDirectoryWatch` | Successful RedSalamander/plugin-initiated mutations affecting watched folders | None | `Phase16_RemoteWatchContractExposure` plus gated remote phases |
| SCP | `builtin/file-system-scp` / `scp` | Copy, move, delete, rename, read, write, create directory | Synthetic `IFileSystemDirectoryWatch` | Successful RedSalamander/plugin-initiated mutations affecting watched folders | None | `Phase16_RemoteWatchContractExposure` plus gated remote phases |
| IMAP | `builtin/file-system-imap` / `imap` | Read only (typed facts keep IMAP read-only; its route is `uncontained` and admission rejects it as either transfer endpoint, I35 XP-08) | Synthetic `IFileSystemDirectoryWatch` | Successful RedSalamander/plugin-initiated mutations affecting watched folders | None | `Phase16_RemoteWatchContractExposure` plus gated remote phases |
| MTP/PTP portable devices | `builtin/file-system-mtp` / `mtp` | Device-dependent read/write via a delete-on-close staged file and bounded WPD streaming; no random writes | No direct watch interface in v1 | Manual refresh/poll; hot-plug invalidates device/session state | WPD device/session identity; no local backing dependency | `mtp.*` deterministic fake-backend memory/watchdog coverage plus gated scratch-folder live smoke |
| S3 | `builtin/file-system-s3` / `s3` | Copy, move, delete, rename, read, write, create directory | Synthetic `IFileSystemDirectoryWatch` | Successful RedSalamander/plugin-initiated mutations affecting watched folders | None | `Phase16_RemoteWatchContractExposure`; live sandbox phase remains configuration-gated |

### MTP/PTP portable-device file system

`builtin/file-system-mtp` exposes Windows Portable Devices (MTP/PTP phones, cameras, and media players) through the same `IFileSystem` contract as other virtual providers. The detailed behavior is specified in `Specs/FileSystem/FileSystem_Mtp.md`.

Required host/plugin contract points:
- The short ID is `mtp`; the embedded protocol identity token `IDS_FILESYSTEMMTP_FSNAME` is intentionally language-neutral.
- Accepted path forms include `mtp:/`, `mtp://`, slash-rooted paths, and connection-manager paths; the plugin normalizes them to one slash-rooted provider path.
- Device roots are the device friendly name (made distinct with ` (n)` only when two connected devices share a folded name); the persistent device id or PnP id is provider metadata on the root item and in the saved profile, never a path suffix.
- Duplicate object display names must be disambiguated with reversible percent-encoded full `puid:` suffixes when available, or full session-scoped `oid:` suffixes. Full identity comparison is ordinal case-sensitive; ambiguous unsuffixed mutation fails closed.
- MTP declares `ordinalCaseSensitive` identity. The plugin may present localized display names, but collision, overwrite, cache, and mutation decisions use the encoded provider path text.
- v1 omits `IFileSystemDirectoryWatch`; device hot-plug and backend events invalidate state, and visible panes rely on refresh/poll.
- Public writes are whole-object staged transfers. Random write is unsupported. Overwrite safety and byte verification are governed by the MTP spec, not by local-file assumptions. Recovery requires a schema-v3 record with matching full device identity, exactly one full temp-PUID rebound, and destination state proved by the recorded original-destination PUID in the same exact-parent enumeration; weak metadata and path occupancy are never mutation authority.
- Runtime refresh must honor the common `RedSalamanderPluginCanUnloadNow()` deferral contract before unregistering resources or calling `FreeLibrary`.

## Error Handling

All interface methods return `HRESULT` values indicating success or failure:

**Success Codes:**
- `S_OK` (0x00000000): Operation succeeded

**Common Error Codes:**
- `E_POINTER` (0x80004003): Null output pointer
- `E_INVALIDARG` (0x80070057): Invalid parameter value (e.g., empty path)
- `E_OUTOFMEMORY` (0x8007000E): Memory allocation failed
- `E_NOINTERFACE` (0x80004002): Requested interface not supported
- `HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND/ERROR_PATH_NOT_FOUND)`: Directory doesn't exist
- `HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED)`: Permission denied
- `HRESULT_FROM_WIN32(ERROR_NOT_READY)`: Drive not ready (removable media)
- `HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED)`: Operation or flag not supported by the plugin
- `HRESULT_FROM_WIN32(ERROR_CANCELLED)`: Operation canceled by user request
- `HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY)`: Batch operation completed with one or more failures
- `HRESULT_FROM_WIN32(ERROR_FILE_EXISTS)` / `HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS)`: Destination exists and overwrite is not allowed
- `HRESULT_FROM_WIN32(ERROR_INSUFFICIENT_BUFFER)`: Directory too large for the reference plugin's maximum buffer (currently 2GB)
- `HRESULT_FROM_WIN32(ERROR_NO_MORE_FILES)`: No more entries (e.g., `IFilesInformation::Get()` index out of range)
- `HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW)`: Size overflow (e.g., `GetAllocatedSize()` cannot represent the value in `unsigned long`)

**Error Handling Pattern:**
```cpp
wil::com_ptr<IFilesInformation> info;
HRESULT hr = fileSystem->ReadDirectoryInfo(path, info.put());
if (FAILED(hr)) {
    if (hr == E_POINTER || hr == E_INVALIDARG) {
        // Invalid parameters
    } else if (hr == E_ACCESSDENIED || hr == HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED)) {
        // Permission denied
    } else if (hr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || hr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND)) {
        // Directory doesn't exist
    } else {
        // Generic error handling
    }
}
```

**Plugin Responsibilities:**
- Return appropriate HRESULT codes for all error conditions
- Do not throw exceptions across COM boundaries
- Log detailed diagnostics internally (use DebugLevel from FactoryOptions)
- Validate all input parameters before use

## Testing

### Test Requirements

**Unit Tests:**
- Factory function with valid/invalid parameters
- Directory enumeration with empty, small, and large directories
- Copy/move/delete/rename (single and batch) with success and failure cases
- Progress callbacks and cancellation (operations and search)
- Unicode filename support (various languages, emoji, special characters)
- Error conditions (invalid paths, access denied, network timeouts)
- Memory leak detection (verify proper cleanup on Release())
- Buffer traversal (NextEntryOffset linkage)

**Integration Tests:**
- Loading plugin DLL from RedSalamander
- Displaying enumerated files in FolderView
- File operations routed through IFileSystem
- Search results populated via IFileSystemSearch
- Sorting and filtering operations
- Icon resolution from FileInfo attributes
- Performance with 10K+ file directories

**Automated Test Coverage:**
- COM reference counting correctness
- Thread safety (concurrent ReadDirectoryInfo calls)
- Memory boundary conditions (large filenames, deep paths)
- Cross-compiler compatibility (MSVC, Clang)

## Performance Considerations

### Optimization Strategies

**1. Buffer Pre-allocation:**
- Estimate buffer size based on typical directory (average 64 bytes per entry)
- Reduce allocations by reserving capacity upfront
- Example: 1000 files × 64 bytes = 64KB initial allocation

**2. Caching:**
- Plugins MUST NOT implement internal caching of directory listings.
- Cache is managed by the host outside the plugin.
- Host cache identity is based on logical plugin context (`pluginId + normalized instanceContext`) plus normalized folder path.

**3. Directory enumeration:**
- The current ABI returns one complete directory result; it has no paged or
  streaming enumeration contract.
- Providers must keep asynchronous enumeration cancellable and must not block
  the UI thread.
- Whether to introduce a paged ABI is a product/architecture decision owned by
  the Atlas remaining-decisions plan, not by this current interface contract.

**4. Batch Operations:**
- Validate upfront where possible (e.g., destination existence) to fail fast
- Throttle progress callbacks to avoid UI churn
- Prefer sequential I/O on spinning disks; allow parallelism only when safe

**5. Search:**
- Stream matches through callbacks instead of buffering large result sets
- Provide periodic progress updates for long-running searches

Concrete performance budgets and evidence rules are owned by
`Specs/Testing/Testing_PerformanceValidation.md` and the provider-specific
specification. Unmeasured generic latency or memory numbers are not part of the
plugin ABI.

The current ABI already supplies file readers/writers through `IFileSystemIO`,
basic metadata writes through `SetFileBasicInformation`, and implementations
for local, archive, FTP/SFTP/SCP, MTP, Microsoft Drive, Google Drive, S3, IMAP,
and test filesystems. External backend polling/subscription and paged directory
enumeration are not current ABI promises; their decision record is
`Specs/Plans/WIP/Operation_Atlas_RemainingSpecificationDecisions_2026-08-04.md`.

## Documentation

### Plugin Developer Guide

**See:** the reference plugin source in `Plugins/FileSystem/` (`Factory.cpp`, `FileSystem.h`, `FileSystem.cpp`) and the public headers in `Common/PlugInterfaces/`.

### API Reference

**See:** `Common/PlugInterfaces/` for authoritative interface definitions.

**Header File:** All interface definitions, structures, and enums are in `Common/PlugInterfaces/`. This is the contract between plugins and RedSalamander.

**Versioning:** Interfaces use COM GUIDs for identity. Breaking changes require new GUIDs (IFileSystem2, etc.). RedSalamander queries for specific versions via QueryInterface.

## AGENTS.md Compliance

This specification follows RedSalamander development guidelines:

- **C++23 Standard**: Use modern C++ features in implementation
- **RAII Patterns**: All resources managed with RAII (COM objects via wil::com_ptr)
- **Smart Pointers**: Use wil::com_ptr for COM interfaces, std::unique_ptr internally
- **No Raw new/delete**: Use RAII wrappers and STL containers
- **Error Handling**: HRESULT return values, THROW_IF_FAILED for internal errors
- **Unicode UTF-16**: All strings are wchar_t*
- **Thread Safety**: Document thread-safety guarantees per interface
- **Performance**: Optimize for common case (local file system, <10K files)

## File and completed-object observation

`FileSystemOptions` optionally borrows `IFileSystemFileWorkCallback` and its cookie. This raw,
non-COM observer is synchronous, serialized within the public operation, and has no cancellation
or pause authority. Providers ignore its HRESULT. The host retains the observer and cookie until
the primary call and borrowed I/O are quiet; UTF-16 report paths are borrowed only until callback
return. Current options and `FileSystemFileWorkProgress` require their exact current `sizeof`.
The host and all tree-built consumers must be rebuilt together; no historical options prefix is
accepted. Existing interface slots and unrelated size-prefix contracts remain unchanged.

A `ScopeSupported` report promises complete logical-leaf reporting for that public call, including
all roots/workers in `CopyItems`. It does not certify byte totals. The separate `scopeBytesKnown`
flag certifies every enumerated payload size, including known zero; otherwise the host needs the
independently summed known sizes of every discovered file-shaped leaf before exposing a complete
byte denominator. Unsupported or incomplete sizes remain unavailable rather than becoming zero.

Each leaf has a nonzero ID unique within the public call. `Begin` may reset attempt bytes on retry,
while the leaf ID and publication fact survive retry and Keep Both retargeting. `Published` means
actual destination publication and is emitted once at that mutation, before subsequent metadata,
proof or cleanup can fail. `Terminal` ends the outer logical-leaf retry scope with Completed,
Skipped, Failed or Canceled disposition; it never reverses a previous publication. Transferring,
Finalizing, Publishing and Verifying describe active work separately from byte completion. A
whole-scope replay that cannot preserve previous leaf identity emits `CountsUnavailable`; copied
count certainty cannot recover during that task. Root results remain the separate item-result API.
A new supported call starts a separate traversal, even if it reuses a callback cookie,
worker ID, leaf ID and path. Discard its predecessor's size sample for that scope.
A worker slot controls placement only. A retired row cannot supply the new file's
completion state, transferred bytes or publication count.

Regular files, including hard-linked files, contribute their payload bytes. Preserved file-shaped
semantic links contribute one discovered/published file and zero transferred payload bytes;
directory-shaped links contribute directory discovery only. Producer-only link events use
`FILESYSTEM_PRODUCER_PROGRESS_STREAM_ID` and never occupy a regular worker meter slot. Observers
are suppressed on host-owned stage, promote, source-cleanup and abandoned-stage cleanup calls.
The Native Copy provider and host bridge implement this contract; other providers retain truthful
legacy byte observations without invented copied-child counts.

Malformed unsuppressed Copy observer reports (including invalid headers/enums/BOOLs or a kind
change for the same logical leaf) return `E_INVALIDARG` and permanently withdraw copied-count
and independently accumulated leaf-size certainty. This does not cancel I/O or erase actual
published facts. A valid independent Native enumeration-size certificate remains available;
malformed leaf information cannot mutate that certified raw total. Suppressed nested observation
never affects primary certainty. A logical leaf's kind is immutable; Keep Both may change only
its destination presentation.

The same optional observer also supports aggregate completed-object observations without changing
the options/progress structure layout or existing interface slots. `ObjectCompleted` with Directory
kind reports a Copy directory only after its traversal/publication completes; Delete reports each
object only after its successful no-follow removal, with its actual removed payload bytes. A
scope must independently certify complete reporting; unsupported/replayed scopes withdraw count
certainty rather than invent zeros or retain duplicate directory completions. Copy's existing
logical-file publication count remains independent of directory completion.

These events do not create regular per-file meters or change discovery totals. The host maintains
actual completed files, folders and bytes through partial deletion, cancellation and retirement.
Owned-stage cleanup, source cleanup and other suppressed nested calls never inflate the selected
operation's user-visible counts. Mutation authority and operation-control pause/cancel remain
separate from these observational events.

`DirectorySkipped` reports a single accepted decision in a Local Copy walk. In a supported
directory scope it carries the ordinary directory kind, both paths, `Skipped`, `S_FALSE`,
no logical leaf ID, unknown size and zero byte counters. Emit it once where the serial
or parallel walker consumes the decision. It adds no files, completed folders or bytes.
A parent propagating the child's partial result must not ask about that same decision again.

`ReplacedExpectedFile` is an optional observation after `Published` on the same regular
file before `Terminal`. Local reports it when the committed stage replaced the expected
occupant. It adds no bytes or files to the publication totals. A host may count a policy
replacement only once, on a matching approval and leaf. Ignore early, stale or duplicate reports.

`ReadOnlyDeleteBlocked` is an observation of an actual read-only refusal from an opened item;
it reports no successful work and authorizes no attribute change. An exact retained host Delete
scope may use it to ask for explicit read-only deletion consent, including after a known partial
subtree deletion. Without that consent, read-only data remains. A generic access-denied status
cannot substitute for this evidence. Providers restore cleared attributes if deletion fails and
continue to honor exact-identity/no-follow checks and cancellation.
