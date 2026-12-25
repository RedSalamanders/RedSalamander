# Plugin Host Model & Cross-FS Bridge

This page is the developer reference for how RedSalamander discovers, loads, and drives COM-style file-system plugins, how plugins call host services back across thread boundaries, and how a copy/move between two different providers is performed by the host-owned streaming bridge.

For the higher-level overview and the user-facing plugin list, see the [Plugin Host Model & the Cross-File-System Bridge](../DeveloperGuide.md#plugin-host-model--the-cross-file-system-bridge) section of the Developer Guide and [Plugins.md](../Plugins.md). The normative ABI contract lives in `Specs/Plugins/Plugins_VirtualFileSystem.md` and `Specs/Plugins/Plugins_PluginAPI.md`; the copy/move conflict contract lives in `Specs/FileSystem/FileSystem_FileOperations.md`.

## Big picture

A pane never calls Win32 file APIs directly. Each pane holds an `IFileSystem` instance produced by a plugin DLL. Three subsystems make this work:

| Subsystem | File / type | Role |
|---|---|---|
| Plugin manager | `RedSalamander/FileSystemPluginManager.cpp` | Discover, load, activate, unload, and refresh provider DLLs |
| Host services | `RedSalamander/HostServices.cpp` (`HostServices`) | Implement `IHost` + sibling interfaces; marshal UI work to the window thread |
| Cross-FS bridge | `RedSalamander/FolderWindow.FileOperations.State.cpp` (`CrossFileSystemBridge`) | Stream bytes reader -> temp -> promote between two unrelated providers |
| Capability gate | `RedSalamander/FolderWindow.FileOperations.cpp` (`CanCrossFileSystemCopyMove`) | Parse provider `GetCapabilities` JSON and decide whether a cross-FS transfer is allowed |
| External actions | `RedSalamander/FileActionResolver.cpp`, `FileActionLauncher.cpp` | Resolve and launch external view/edit programs |

The plugin-facing interfaces are defined in `Common/PlugInterfaces/` (`Factory.h`, `Host.h`, `FileSystem.h`, `Informations.h`).

## FileSystemPluginManager lifecycle

`FileSystemPluginManager` is a process singleton (`GetInstance()`). Plugin DLLs export the C entry points declared in `Common/PlugInterfaces/Factory.h`:

| Export | Purpose |
|---|---|
| `RedSalamanderEnumeratePlugins` | List `PluginMetaData` rows; one DLL may advertise several logical plugins |
| `RedSalamanderCreate` | Instantiate the requested plugin id, given an `IHost*` and `FactoryOptions` |
| `RedSalamanderGetConfigurationSchema` | Optional static schema fetch without a live instance |
| `RedSalamanderPluginShutdown` | Optional module-level quiet point (idempotent, non-throwing) |
| `RedSalamanderPluginRetainModuleUntilProcessExit` | Optional: keep the DLL mapped for OS process teardown |

### Discover and load

`Discover()` builds candidates from three origins captured in `PluginEntry::origin`:

- `PluginOrigin::Embedded` — built-in DLLs shipped next to the executable.
- `PluginOrigin::Optional` — every DLL under the optional `Plugins\` directory.
- `PluginOrigin::Custom` — paths the user added via `AddCustomPluginPath` (persisted in `settings.plugins.customPluginPaths`).

For each DLL, the manager calls `RedSalamanderEnumeratePlugins` to read `PluginMetaData` rows. A `PluginEntry` is created per advertised logical plugin, carrying the `factoryPluginId` that enumeration reported.

`EnsureLoaded()` performs the actual load and is idempotent (it returns `S_OK` immediately when `module`, `fileSystem`, and `informations` are already populated). It:

1. `LoadLibraryExW(path, nullptr, LOAD_WITH_ALTERED_SEARCH_PATH)`.
2. Registers the module as a localization resource owner (unregistered on any later failure via `wil::scope_exit`).
3. Resolves `RedSalamanderCreate` with `GetProcAddress` — a missing export fails the entry with `ERROR_PROC_NOT_FOUND`.
4. Calls the factory: `createFactory(__uuidof(IFileSystem), &options, GetHostServices(), entry.factoryPluginId.c_str(), fileSystem.put_void())`. The `IHost*` passed in is the host-services singleton.
5. `QueryInterface`s the instance for `IInformations` and reads `GetMetaData`. The reported `id` must match `factoryPluginId` (case-insensitive) or the entry fails with `E_FAIL`; `shortId` is validated by `IsValidShortId`.
6. Applies persisted JSON configuration via `ApplyConfigurationFromSettings` -> `IInformations::SetConfiguration`.

On success the entry is marked `loadable`, the COM pointers (`fileSystem`, `informations`) and the `wil::unique_hmodule` are stored, and the resource-owner registration is kept.

### Active plugin

Exactly one plugin is "active" per `_activePluginId`. `SetActivePlugin()` clears any disabled flag, calls `EnsureLoaded()`, then mirrors the id into `settings.plugins.currentFileSystemPluginId` and `SessionState`. `DisablePlugin()` of the active plugin first switches to the first other loadable, enabled plugin (or fails with `ERROR_ACCESS_DENIED` when none exists).

### Quiet point and unload

`Unload()` centralizes teardown in a strict order:

1. Release the COM instances first (`entry.informations = nullptr; entry.fileSystem = nullptr;`).
2. Call the optional `RedSalamanderPluginShutdown` export, if present. By contract this is the plugin's quiet point: after it returns, no DLL-global worker may call host callbacks or touch state that is about to be freed. It must be idempotent and non-throwing.
3. `Localization::UnregisterResourceOwner` for the module.
4. Decide how to release the `HMODULE` based on `ModuleUnloadMode`.

`ModuleUnloadMode` controls the final step:

- `FreeLibrary` — the normal path (runtime refresh, enable/disable, re-discovery). The module is released with `entry.module.reset()` so a fresh DLL image can be loaded later. The retain vote is **not** consulted here.
- `ProcessShutdown` — only here is `RedSalamanderPluginRetainModuleUntilProcessExit` queried. If it returns `TRUE`, the `HMODULE` is leaked (`entry.module.release()`) so process teardown does not race driver/global cleanup; otherwise it is released normally.

`Shutdown()` persists each plugin's configuration (`PersistConfigurationToSettings`, gated by `IInformations::SomethingToSave`), then calls `UnloadAll(ModuleUnloadMode::ProcessShutdown)`, which unloads entries in reverse order. Runtime `Refresh()` and the enable/disable/remove operations route through `EnsureLoaded`/`Unload` with `FreeLibrary` mode, which is why a refresh always releases the old image even if the plugin voted to retain at process exit.

## Host services and thread marshaling

`GetHostServices()` (`HostServices.cpp`) returns a never-deleted singleton (its `Release()` only decrements a refcount; it is process-lifetime). The class implements `IHost` plus the sibling interfaces from `Common/PlugInterfaces/Host.h`, each reachable via `QueryInterface`:

| Interface | Methods |
|---|---|
| `IHost` | Root object (extensible) |
| `IHostAlerts` | `ShowAlert`, `ClearAlert` |
| `IHostPrompts` | `ShowPrompt` |
| `IHostConnections` | Connection manager, secret get/set/prompt/clear, FTP upgrade |
| `IHostPaneExecute` | `ExecuteInActivePane` |
| `IHostViewers` | `OpenViewer` |

### The marshaling rule

Plugin code may call these methods on **any** worker thread, but the UI work has to run on the FolderWindow thread. Every method first resolves the host window (`GetInitializedHostWindow`) and checks `IsCurrentThreadWindowThread()`:

- **On the window thread** — call the real `*OnUiThread` handler directly.
- **Off the window thread** — build a heap payload struct (e.g. `PendingAlert`, `PendingPrompt`, `PendingConnectionSecret`) that owns deep copies of all caller strings, then hand it to the window.

Off-thread calls split by whether the caller needs a synchronous result:

| Direction | Transport | Examples |
|---|---|---|
| Fire-and-forget (no result needed) | `PostMessagePayload` (async; payload ownership transferred with `std::move`) | `ShowAlert`, `ClearAlert`, `ExecuteInActivePane` |
| Result-returning (must block) | `SendMessagePayload` / `TakeMessagePayload<T>` (synchronous; token-validated ownership transfer and `HRESULT` result) | `ShowPrompt`, `ShowConnectionManager`, `GetConnectionJsonUtf8`, `GetConnectionSecret`, `SetConnectionSecret`, `DeleteConnectionSecret`, `PromptForConnectionSecret`, `ClearCachedConnectionSecret`, `UpgradeFtpAnonymousToPassword`, `OpenViewer` |

Both synchronous and asynchronous calls transfer a `std::unique_ptr` through the shared payload registry and put only
an opaque nonzero token in `lParam`. The receiver uses `TakeMessagePayload<T>(hwnd, message, lParam)`; it must never
cast the token to a pointer. Synchronous payloads may reference caller-owned output slots because the sender remains
blocked until dispatch returns. If a synchronous request is not taken and completed, the caller returns a failure.

### kHost* dispatch

The window proc calls `TryHandleHostServicesWindowMessage(message, wParam, lParam, result)`, which forwards to `HostServices::TryHandleMessage`. That method switches on the `WndMsg::kHost*` message ids and, for each, recovers the payload and invokes the matching `*OnUiThread` handler:

- Payloads are recovered with `TakeMessagePayload<T>(hwnd, message, lParam)` (takes ownership from the registry). A null
  result from a nonzero token is stale, drained, unregistered, or type-mismatched and is ignored.

Message ids include `kHostShowAlert`, `kHostClearAlert`, `kHostShowPrompt`, `kHostShowConnectionManager`, `kHostGetConnectionJsonUtf8`, `kHostGetConnectionSecret`, `kHostSetConnectionSecret`, `kHostDeleteConnectionSecret`, `kHostPromptConnectionSecret`, `kHostClearCachedConnectionSecret`, `kHostUpgradeFtpAnonymousToPassword`, `kHostExecuteInPane`, and `kHostOpenViewer`.

### ABI validation

Every request struct carries `version` and `sizeBytes`. Handlers reject mismatches with `E_INVALIDARG` before reading any other field (`request->version != 1 || request->sizeBytes < sizeof(...)`). This is the same append-only ABI evolution contract documented in `Common/PlugInterfaces/Host.h` and `Specs/Plugins/Plugins_PluginAPI.md`.

## Capability gating for cross-FS copy/move

When a copy/move resolves a different `IFileSystem` instance for the source and destination panes, the host cannot delegate to a single plugin. The transfer is gated first, then executed by the bridge.

The host uses typed route facts for the requested path and operation. `IFileSystem::GetCapabilities` still supplies the version-1 JSON for diagnostics and compatibility. Missing or malformed executable route facts cause the host to refuse the operation. [Provider capability contract](../../Specs/Plugins/Plugins_VirtualFileSystem.md#4d-typed-route-capabilities-ifilesystemroutecapabilities-mandatory)

For a cross-filesystem transfer, the source needs Read and the destination needs Write. Both must supply stable path identity and a contained cancellation route. The source's typed Export query must admit the destination plugin ID, and the destination's Import query must admit the source plugin ID.

The host can choose **Copy and keep originals** for Move when the Copy direction is admitted and source removal cannot be qualified. This route requires explicit consent. Managed Move needs a qualified removal route and proof that the destination was delivered.

Same-filesystem Copy, Move, Rename and Delete use `CanSameFileSystemOperation`. Rename requires the provider's Rename capability, stable path identity and a contained route. Delete admission depends on the requested Recycle or permanent mode.

## The cross-FS bridge

`CrossFileSystemBridge` (`FolderWindow.FileOperations.State.cpp`) performs the byte-level transfer. It `QueryInterface`s `IFileSystemIO` on both providers (`IFileSystemDirectoryOperations` on the destination for directory creation) and uses `IFileReader`/`IFileWriter` from `Common/PlugInterfaces/FileSystem.h`.

### Buffer sizing

The transfer buffer size is resolved by `ResolveAdaptiveCrossFsBridgeBufferBytes`, which combines:

- the configured `settings.fileOperations.crossFsBridgeBufferSizeKB` (default `4096` KB, clamped to `512`..`16384` KB), and
- per-endpoint `IFileSystem::GetTransferHints` (`preferredBufferBytes`) and `GetStorageCharacteristics`.

The resolved value is cached in `task._resolvedCrossFsBridgeBufferBytes` for diagnostics.

### Per-file transfer and publication

The bridge selects a writer for the admitted destination and the exact grants for this attempt.
An identity-owned stage uses an exclusively created sibling and retains its exact object authority
through the copy and publication. `MakeTempDestinationPath` generates a candidate of the form
`<destination>.<128-bit-hex>_<streamId>.rs-tmp` using `BCryptGenRandom`. The name reduces collisions.
Exclusive creation and the retained object establish ownership.

The bridge pumps bytes through the reader and writer, checks any known source size against the
copied bytes, and commits the writer. It applies supported metadata to the owned stage and
resolves any required loss consent before publishing. The stage publishes through `PublishAs`
using the applicable exact destination authority. A qualified provider can instead condition
publication on the observed occupant facts through `IFileSystemExpectedOccupantPublication`.

A provider can also qualify an atomic-final writer for the exact path and grants. Its writes are
private until `Commit()`. A replacement grant applies only while the provider can enforce it at
publication. The bridge withholds replacement on routes that lack that proof.

If the attempt stops before publishing an owned stage, the bridge uses `AbortOwnedObject` with
its retained authority and a separate bounded cleanup budget. A refused or uncertain abort is
reported as retained or unknown cleanup, alongside the independent publication result. Retrying
the copy requires a proved non-commit and a clean stage. For a managed Move, source cleanup can run
only after the delivered destination and any required verification are proved and the source still
matches its accepted facts.

### Serial vs producer/consumer pipeline

`ShouldUseBufferedPipeline(fileTotalBytes, bufferBytes)` decides the pump mode. In production it returns true only when the file is larger than one buffer (`bufferBytes > 0 && fileTotalBytes > bufferBytes`); under `ENABLE_TESTS`, a self-test override (`GetBridgePipelineModeOverride`) can force `Disabled` or `Enabled`.

- **Serial** (`copySerial`) — a single loop reads a buffer from the source then writes it to the destination, one buffer at a time. This is also the fallback when the secondary buffer cannot be allocated or the reader `std::jthread` cannot be created (`std::system_error`).
- **Producer/consumer** — two `BufferSlot`s and a second buffer enable double-buffering. A `std::jthread` reader fills the next slot (`pipelineReader->Read`) while the calling thread (the writer) drains the ready slot (`writer->Write`). Coordination uses one `std::mutex` + `std::condition_variable`; `pipelineStop`, `readerFinished`, and per-slot `ready` flags drive handoff. On cancel/error the writer sets `pipelineStop`, notifies, and `join()`s the reader before returning. Reader/writer wait and I/O times are accumulated into `BridgeCopyPerf` (`readerWaitUs`, `writerWaitUs`, `readUs`, `writeUs`).

Both modes share the same accounting: per-write they advance `fileCompletedBytes`, atomically advance the task's `overallCompletedBytes`, call `maybeReportProgress` (throttled to `ProgressIntervalMs` = 200 ms, forced when a file completes), and call `ThrottleThreadSafe` to honor any bandwidth limit. `WaitWhilePaused` and `CancelRequested` (which checks both `task._cancelled` and the `std::stop_token`) are polled in the inner loops so pause/cancel stay responsive.

### Directories, conflicts, and reparse points

Directory-vs-directory existence is a **merge**, not a conflict (per the `IFileSystem` copy/move contract in `FileSystem.h` and `Specs/FileSystem/FileSystem_FileOperations.md`): the bridge recurses into the existing destination directory and never fails the whole transfer on the first collision. File-vs-file (or type-mismatch) collisions are raised as **per-file** conflicts through `BridgeCallback` -> `IFileSystemCallback::FileSystemIssue`; the host serializes those prompts and caches apply-to-all answers. A file may not replace a directory through the bridge. Files answered Skip increment `skippedFileConflictCount` (the file is preserved at the source for a move) and the transfer ends `ERROR_PARTIAL_COPY`. Reparse points are handled per `reparsePointPolicy`.

### Progress, cancellation, and callbacks

The bridge reports progress through a `BridgeCallback` (an `IFileSystemCallback` adapter) guarded by `callbackMutex`. Each worker uses a distinct, stable `progressStreamId` so concurrent streams stay correlated — matching the `IFileSystemCallback` contract that parallel workers must report distinct stream ids and never invoke callbacks concurrently for one operation. Performance counters (`bridgeCopyUs`, `bridgeReadUs`, `bridgeWriteUs`, `bridgeReaderWaitUs`, `bridgeWriterWaitUs`, admission/queue depth counts) are emitted via `Debug::Perf::Emit` at completion.

## External file actions (view/edit launch)

When an item is opened with an external program rather than a built-in viewer, two helpers cooperate:

- `FileActionResolver` (`FileActionResolver.h`) resolves which `FileActionDefinition` applies. `ResolveViewerAction`/`ResolveEditorAction` take a `Request` (a `Command` such as `View`/`Edit`/`EditNew`, the item path, and the computer name) and return a `Resolution` whose `Reason` records why an action matched (e.g. `ComputerExtensionRule`, `GlobalDefaultRule`) or did not (`NoAssociation`, `ActionDisabled`, `ActionNotApplicable`). `CollectAssociatedEditorActions`/`CollectApplicableActions` and `ActionAppliesToContext` enumerate the per-context candidates.
- `FileActionLauncher` (`FileActionLauncher.h`) turns a resolved action into an actual process. `ExpandMacros` substitutes a `MacroContext` (item path, current/opposite-pane directories, a written selected-paths file, selected paths, computer name) into the template; `BuildExternalLaunchPlan` produces a `LaunchPlan` (executable, arguments, working directory, and any temp files to clean up after exit); `LaunchExternalPlan` runs it with `LaunchOptions` (owner window, show command, optional wait-for-exit and process-handle capture) and reports a `LaunchResult`.

## Gotchas

- **Admission uses the executable route.** The host refuses an unsupported or uncontained route before starting mutations.
- **Never assume host-services UI is synchronous off-thread.** Prompts and secret reads block via `SendMessageW`; alerts and pane-execute do not block (`PostMessagePayload`). Calling an alert and immediately expecting the user to have responded is a bug.
- **The retain vote only applies at process shutdown.** Runtime refresh always releases the old module so a fresh DLL image can be loaded.
- **Publication and cleanup have separate results.** A provider can lose the final reply after committing. The host preserves delivered objects and retained stages while it reports an unknown result.

See also: [FileOperations.md](../FileOperations.md) for user-facing copy/move/queue behavior, [Plugins.md](../Plugins.md) and [RemoteFileSystems.md](../RemoteFileSystems.md) for the provider list, and `Specs/Plugins/Plugins_VirtualFileSystem.md` for the full capability and `pathIdentity` JSON contracts.
