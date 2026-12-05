# H5 DxUi API 6 consumer adoption

Status: **ACTIVE** (moved from HOLD on 2026-12-05). Owner: RedSalamander's DxUi build and test maintainer.

This plan receives the RedHome D20 adoption scope for CV-5-06, CV-6-04 and CV-6-08, together with Divergence Register items H-01, H-02, H-05, H-14 and H-19. I31 and H4 retain their earlier tooling and platform qualification records. [Convergence plan](https://github.com/RedSalamanders/RedHome/blob/main/wiki/Working-From-RedHome.md#plan-and-owner-decisions) · [I31](DxUi_HostMessagesToolsetAndRestore_2026-10-01.md) · [H4](DxUi_DeferredPlatformQualification_2026-09-13.md)

Owning contracts are the [DxUi integration guide](../../../docs/DxUi.md), [toolchain](../../Build/Build_Toolchain.md#pinned-dxui-consumption), [CI](../../Build/Build_UnifiedCI.md), [shared grid](../../UI/UI_DxUiSharedGrid.md), [shared helpers](../../Core/Core_SharedHelpers.md), [crash handling](../../Core/Core_CrashHandling.md), and [validation evidence](../../Testing/Testing_RunEvidence.md).

## Pin selection and rollback pair

- **Selected producer pin**: `DxUi` `main` commit `912cb21f4ba8a0ad9cae3a5cf8f66d3c210ac58e` (`apiRevision: 6`, target `DxUi`). Backed by DxUi hosted x64 + native ARM64 `Qualify main Release` + production SDK run `47264214273`. Later `main` commit `ae64e7fee` is deliberately excluded because its `Qualify main Release` run `47397006247` failed regression on both architectures. [DxUi capability manifest](https://github.com/RedSalamanders/DxUi/blob/912cb21f4ba8a0ad9cae3a5cf8f66d3c210ac58e/capabilities.json) · [DxUi upgrade notes](https://github.com/RedSalamanders/DxUi/blob/912cb21f4ba8a0ad9cae3a5cf8f66d3c210ac58e/docs/upgrade.md)
- **Rollback pair**: Rebased onto RedSalamander `origin/main` `ab2273cf837007a61397a5887b0aab021b0290f1` (PRs `#510`, `#511`; pre-rebase branch point was `c3d4f3b880a75c06eb977789e363c20d1188c553`) with `Dependencies/DxUi.lock.json` pinned to `7fb2ab71852087d93b3a3e5b3ba504c37f56267c` (`apiRevision: 4`). A rollback must revert the consumer adapters, failure host bridge, build-policy alignment and lock together.

## Adoption sequence

1. [x] **Pin, restore, and shared build policy (`CV-5-06`, `CV-6-04`)**
   - Update `Dependencies/DxUi.lock.json` to `912cb21f4ba8a0ad9cae3a5cf8f66d3c210ac58e` (`apiRevision: 6`) and `.ci/project.json` `.ci-engine` pin to `d8ace2938e23e4a325b235bb0e567d34b255af68`.
   - Align `Directory.Build.props` (`NativeBuildVcpkgTriplet`) and `Build/NativeBuildPolicy.targets` (`NativeBuildVcpkgTriplet`, `TargetName`-scoped private SDK include paths) with DxUi `912cb21f4`, preserving RedSalamander's `RSVcpkgTriplet`, `RSBuildCompilerDebugInformation`, and six-profile rules.
   - Restore clean DxUi dependencies for x64 and ARM64 (`Debug`, `ASan Debug`) and reconcile `THIRD-PARTY-NOTICES.md`.
2. [x] **Multi-module failure host and plugin registration (`H-02`)**
   - Add `Common/DxUiFailureHostBridge.h` & `Common/Common/DxUiFailureHostBridge.cpp` (`COMMON_API`) so process EXEs publish `DxUi::Failure::ProcessHooks` (`PublishProcessDxUiFailureServices`, size + protocol checked, fail-closed) and deferred module detach hooks (`RegisterDeferredDxUiModule`, `UnregisterDeferredDxUiModule`, `TryDetachDeferredDxUiModules`) without making `Common.dll` link `DxUi.lib`.
   - Add `Common/DxUiFailureHost.h` (`Start`, `Retire`, `StopWriterThread`) for process owners (`RedSalamander.exe`, `RedConfigure.exe`, `ProductUiTests.exe`, `RedConfigureTests.exe`, `PerformanceTests2.dll`, `ViewerPETests.exe`, `ViewerSqliteTests.exe`, `PluginContractTests.exe`).
   - Route `DxUi` exception-bearing fatal boundaries through `ReportDxUiFailure` -> `CrashHandler::WriteExceptionDump` in `RedSalamander/RedSalamander.cpp` & `RedSalamander/CrashHandler.{h,cpp}` so local minidumps and restart markers write through RedSalamander's single fault writer.
   - Add `Common/DxUiPluginFailureRegistration.h` (`EnsureRegistered`, `TryDetach`, `CanUnloadNow`, `RequestShutdown`, `DeferredDetachRegistrationGuard`) and wire all 8 DxUi-linking plugin DLLs (`Terminal`, `ViewerImgRaw`, `ViewerPE`, `ViewerSpace`, `ViewerSqlite`, `ViewerText`, `ViewerVLC`, `ViewerWeb`) to `RedSalamanderPluginShutdown` / `RedSalamanderPluginCanUnloadNow`.
   - Shut down process UI singletons (`ShutdownHostServicesUi()`, `ShutdownCommandPaletteWindow()`, `ShutdownFloatingTerminalWindow()`) before `FileSystemPluginManager::Shutdown`, `ViewerPluginManager::Shutdown`, `DxUi::ShutdownAllWindowHostsForProcessExit()`, and `Common::DxUiFailureHost` retirement, and audit plugin unload paths so `RedSalamanderPluginShutdown()` runs before `FreeLibrary`.
3. [x] **Consumer C++ API 5/6 adaptations and `H-05` / `H-14` / `H-19` dispositions**
   - Enclose direct control construction/mutation outside `WindowHost::HandleMessage` in `DxUi::Failure::Scope`.
   - Forward `WM_SETTINGCHANGE` to `DxUi::RefreshUserSettings()`.
   - Verify native frame pacing, partial present, registered-message forwarding (`0xC000..0xFFFF`), exception boundaries (`std::bad_alloc` fatal, no `catch (...)`), and 5-code device-loss handling (`H-19`).
   - Document `H-05` (`DxUi::Debug`) and `H-14` (`PostedPayload.h`) dispositions: both remain private `src/Support/` headers in DxUi `912cb21f4`, so RedSalamander retains `Debug::` and `Common/Helpers.h` (`PostMessagePayload`/`TakeMessagePayload`).
4. [x] **Consumer behavioral and tooling tests**
   - Add `ProductUiTests` coverage (`TestDxUiApi6FailureHostBridgeAndModuleLifecycle`) for `Common.dll` failure-host bridge fail-closed checks, `DxUi::Failure::Scope`, `WM_SETTINGCHANGE` (`RefreshUserSettings`), and module lifecycle, plus `drainThreadQueue()` in `TestContiguousPostedPayloadCoalescingPreservesQueueOrderAndOperationKeys`.
   - Update `PluginContractTests` verification (`Step5c`) for DxUi-linking plugin load -> create -> `RedSalamanderPluginShutdown()` -> `RedSalamanderPluginCanUnloadNow() == TRUE` -> unload.
   - Update `Tools/Tests/DxUiDependency.Tests.ps1`, `Tools/Tests/BuildProjectSelection.Tests.ps1`, and `Tools/Tests/TestHarnessSourceContracts.Tests.ps1`, and keep `ReleaseWorkflowPolicy.Tests.ps1`, `BuildReproducibility.Tests.ps1`, and `ReleaseBuildPolicyCheck.ps1` passing with security/sandbox/export guards intact.
5. [x] **Local six-profile qualification and static gates**
   - Build all 6 native profiles (`x64`/`ARM64` × `Debug`/`Release`/`ASan Debug`) on the exact final C++ source with `0 Warning(s), 0 Error(s)`.
   - Build x64 portable Release ZIP and pass clean-extraction `PluginContractTests.exe --package-smoke`.
   - Pass standalone and non-activating x64 runtime suites (`Debug` & `ASan Debug`) under `Z:\RedSalamander.Perf` plus formatting, member-naming, spec, and changelog gates.
6. [x] **Reconcile specs, docs, capabilities, and changelog fragment**
   - Update `docs/DxUi.md`, `Specs/Build/Build_Toolchain.md`, `Specs/UI/UI_DxUiSharedGrid.md`, `Specs/Core/Core_SharedHelpers.md`, `Specs/Core/Core_CrashHandling.md`, `Specs/NormativeConsistency.json`, keep `DxUi API 6 consumer migration` in `capabilities.json` `"pending"` until D21 closes, and add `Changes/2026-12-05-dxui-api6-adoption.md`.
7. [ ] **Remaining D21 hosted, ARM64, and interactive gates (before Done archive)**
   - Hosted x64 + native ARM64 Release regression and clean-extraction production ZIP smoke (`Qualify main Release` / CI).
   - Native ARM64 runtime execution of `ProductUiTests`, `RedConfigureTests`, `ViewerPETests`, `ViewerSqliteTests`, `PluginContractTests`, and `RedSalamander` self-tests.
   - Authorized `RequiresInteractiveDesktop` suites (`Commands`, `FileOperations`, `ViewerPETests.Interactive`, `ViewerSqliteTests.Interactive`, plus active-desktop WGC/witness `ViewerPETests --group=noninteractive`) under the governed desktop lease.
   - Archive this plan into `Specs/Plans/Done/` through protected Done-history admission only after the gates above close.

## Validation receipts (2026-12-05, branch `ej/dxui-api6-adoption-20261205`, rebased onto `origin/main` `ab2273cf8`)

- **Six-profile matrix builds (`0 Warning(s), 0 Error(s)` on exact post-rebase source `b626e24da`)**:
  - `x64 | Debug`: `msbuild-20261205_182321_457-pid16192-3d130cc1.log`
  - `x64 | Release` (via `.\package.ps1 -Platform x64`): `msbuild-20261205_184552_260-pid18148-32642f5a.log`
  - `x64 | ASan Debug`: `msbuild-20261205_185033_839-pid18148-ba80089a.log`
  - `ARM64 | Debug`: `msbuild-20261205_185637_885-pid69060-429d9c8a.log`
  - `ARM64 | Release`: `msbuild-20261205_190350_763-pid69060-d573cb2e.log`
  - `ARM64 | ASan Debug`: `msbuild-20261205_191132_718-pid69060-99096103.log`
- **Portable packaging & smoke (`b626e24da`)**:
  - `.\package.ps1 -Platform x64`: `RedSalamander-7.0.1-x64-Portable.zip` (`30,554,295` bytes), `PluginContractTests package smoke passed.` + `Portable package app startup and all built-in plugin contracts passed.` (exit `0`).
- **Post-rebase canonical `Run-AllTests.ps1` non-activating suites (`x64 Debug`, `Z:\RedSalamander.Perf`)**:
  - `standalone.crash-handling` + `selftest.compare-directories`: exit `0` (`Z:\RedSalamander.Perf\evidence\completed-runs\20261205T172937Z-89504-b5c75c1d52734fbf8cf9407c27d1c65e`).
  - `standalone.plugin-contract` + `standalone.red-configure` + `viewer-sqlite.noninteractive`: exit `0` (`Z:\RedSalamander.Perf\evidence\completed-runs\20261205T174201Z-65308-19cf60bc9af448649185777305b9e315`).
- **Pre-rebase non-activating x64 `Debug` & `ASan Debug` runtime suites (matching C++ code prior to `#510`/`#511` rebase, `Z:\RedSalamander.Perf`, zero ASan reports and zero `0xE0445855` teardown faults)**:
  - `RedSalamander.exe --help`, `RedSalamander.exe --compare-selftest --selftest-no-activate` (`passed=256 failed=0 skipped=30`), `CrashHandlingTests.exe`, `PluginContractTests.exe`, `RedConfigureTests.exe`, `ViewerSqliteTests.exe --group=noninteractive`, `SettingsSchemaTests.exe`, `LocalizationTests.exe`, `FileSystemCurlTests.exe`, `PerformanceTests2.dll` (`15/15`), and 3 `--no-activate` `ViewerPETests.exe` close-safety cases exited `0` on both profiles. `ProductUiTests.exe` passed `TestDxUiApi6FailureHostBridgeAndModuleLifecycle` (`4/5` Debug, `3/5` ASan Debug; remaining runs hit pre-existing ambient thread-queue message race in `only contiguous payloads for the current operation are reduced`).
- **Pester / policy checks**:
  - Post-rebase: `Tools/Tests/TestHarnessSourceContracts.Tests.ps1` + `Tools/Tests/DxUiDependency.Tests.ps1`: `281/281` passed (`0` failed, `0` skipped — `#510` resolved the 2 prior FileOperations Pester failures).
  - Pre-rebase unchanged suites: `ReleaseWorkflowPolicy.Tests.ps1` (`43/43`), `BuildProjectSelection.Tests.ps1` (`10/10`), `BuildReproducibility.Tests.ps1` (`48/48`), `Tools\Tests\ReleaseBuildPolicyCheck.ps1` (`exit 0`).
- **Deferred active-desktop / interactive desktop observation**:
  - `viewer-pe.noninteractive` (`Z:\RedSalamander.Perf\evidence\completed-runs\20261205T173504Z-79136-995aa05cfda640a9b7168dcd92286002`) exited `1` inside the sandboxed `WinSta0\exebox-...` agent desktop where `EnumWindows` returns `FALSE`, `DesktopObservation` fails with `ObservationUnavailable (2)`, WGC returns `0x80070057`, and non-input `SwapChain::Present` occlusion (`!= S_OK`) blocks `_presentedLayoutGeneration` (`ViewerSpace.cpp:5441`). Accordingly, `viewer-pe.noninteractive` and `RequiresInteractiveDesktop` suites (`Commands`, `FileOperations`, `viewer-pe.interactive`, `viewer-sqlite.interactive`) remain open under item `7` until executed on an interactive `WinSta0\Default` desktop session alongside hosted CI and native ARM64 `Qualify main Release`.
