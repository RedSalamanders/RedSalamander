# Official Build Toolchain Identity

## Build discovery and preparation failures

Every guarded standalone resource-satellite ProjectReference must have the same
satellite in its owning solution project's ProjectDependencies. Solution builds
disable those references when CurrentSolutionConfigurationContents is populated,
so the explicit solution graph must preserve all locales for selected application,
configuration, plugin and test builds.

Host-ordered MSBuild executable discovery is shared by the ordinary build and DxUi
SDK artifact reopener. Within one selected installation it prefers native 64-bit,
then runnable 64-bit emulation, then x86; x64 hosts never select ARM64 executables.
Explicit GitHub workflow-selected MSBuild remains independently validated and bound
to its original receipt hash. SDK consumer preflight uses the same sanitized,
contained, dependency-scoped invocation and `/nr:false` policy as compilation.
The shared workflow-selection helper gives an explicit `MSBUILD_EXE_PATH` priority
and refuses invalid selections without fallback. With that variable absent, a valid
PATH-selected MSBuild chooses its own installation and host-ordered executable before
latest-instance discovery. Build, SDK reopen and vcpkg dependency installation preserve
that same PATH-only installation even when another registered instance is newer.
Direct vcpkg callers retain their existing explicit-path installation parser; executable
admission for builds and SDK artifacts remains subject to the stricter shared helper.

Pinned DxUi restoration uses the current PowerShell executable, performs read-only
Git status checks without optional index locks, and serializes the complete native
policy identity without truncating its nested fields. A failed explicit Clean stops
the build before compilation and receipt publication. Rebuild already cleans its
selected graph and must not receive a second preceding Clean pass.

## Diagnostic code analysis

Use `build.ps1 -Analyze` to enable MSVC code analysis on first-party
C++ sources (`/p:RSAnalysisRunId`, which enables `PREfast`). It resolves and
reports the actual MSBuild target (`Build` for solution builds or the selected
project/union `MSBuildTarget`) rather than invoking a synthetic `Analyze`
target. Configuration, platform, project selection and the MSBuild worker limit
use the ordinary source build arguments. Prepare the same pinned dependencies as
for an ordinary build. The command accepts an explicit diagnostic build number
and uses 1 by default without updating the ordinary build's version state.

First-party member-naming conformance (RedHome H-27 / CI-04) is validated in
compiler-free PR CI via `.ci-engine/Tools/Test-MemberNaming.ps1 -Root .` against
the repository-root `.clang-tidy`, while semantic Clang-Tidy translation-unit
checks run explicitly via `-CompilationDatabaseDirectory` and `-Source` when a
native compilation database is supplied.

Each run starts with fresh application, plugin, language and intermediate
outputs under `.build/analysis/<run-id>/`. MSBuild verifies containment
before build preparation and rejects Clean or Rebuild for this mode.
The ordinary build, test and package receipts are untouched. SDK,
packaging and production/release switches are incompatible with analysis.
Native diagnostics use the normal zero-warning policy. Retain the
console log and source when reporting analysis results.

## Explicit local SDK application builds

`Tools/Build-LocalSdkCandidate.ps1` builds the Release application and its plugin
closure against a frozen, independently hashed local DxUi descriptor. The native
MSBuild executable is explicitly selected by the application caller; the shared
broker verifies actual toolchain/ABI metadata. The canonical solution mapper owns
the application target. `RSOutputRoot` defaults to `RSBuildRoot`. A separate SDK
output root requires the local SDK contract and a live shared compiler/output
lease before any project writes. Application, plugins, language resources and intermediates all
use that root. Projects without DxUi verify output ownership without importing its
headers/archive; actual DxUi consumers keep the full ABI guard.

Ordinary platform dependency and terminal inputs must already be prepared. Local
SDK compilation disables automatic installation with `VcpkgManifestInstall=false`,
preserving manifest-mode include/library resolution, and disables terminal dependency building. An
explicit positive build number bypasses ordinary mutable version allocation. It holds the existing platform
dependency lock, refusing abandoned or contaminated state without repair. It does
not replace ordinary outputs, change managed pins, run tests, package or publish.
Its build/link record explicitly grants no test, repository, production or native
ARM64 runtime qualification. The current local and main gates remain required.

## Owned compiler metadata services

`New-RSProcessStartInfo` delegates private Windows MSVC metadata endpoints to the
exact pinned shared `Ci.Policy` helper after applying the child environment.
Every factory-created child receives a fresh endpoint, including both direct
and streaming MSBuild routes. The parent environment is preserved; inherited or
caller-supplied shared endpoint aliases cannot couple independent owned jobs.
The existing contained-process environment block transports that endpoint without
changing native arguments, flags, process identity or ownership/cleanup rules.
Low-level controlled service-lifetime probes retain their explicit fixture PSI.

Background dependency installation and the sanitized SDK/MSBuild wrapper use the
existing `Invoke-RSStreamingProcess` route with both streams captured and
`CreateNoWindow=true`, retaining artifact-operation delegation, dependency/profile
locks, literal arguments, child environment and exact exit status. Do not send
these callers through the uncaptured interactive `Invoke-RSProcess` route: a
console child of a no-console parent can otherwise create a secondary console
window/default-terminal UX. A hidden inbox console-server association may remain
with a no-window launch; its process count is diagnostic, not a zero-count gate. The
ordinary interactive `build.ps1` path and shared helper defaults remain unchanged.
Receipt vcpkg identity and hosted cache keys cover the complete installer/manifest,
safety/tool/discovery/lock/streaming/environment and pinned-engine policy dependency
closure; source mutation controls and the workflow parity guard keep those sets
aligned. The launch suppresses that secondary window/handoff path, but does not identify
the creator or payload of a historical foreign terminal or grant cleanup rights.

Local tools require `.ci-engine` restored at the exact `.ci/project.json` commit,
including Source builds. CI restores this pinned dependency automatically. Shared
component controls and focused local process tests remain distinct from native
product, ARM64 and sanitizer qualification.

Before a first local build, clone `https://github.com/RedSalamanders/.github.git`
into `.ci-engine` if that directory is absent. For an existing ordinary independent
clone, inspect `git -C .ci-engine status --short` and preserve any local changes.
On a clean checkout, restore the manifest pin explicitly:

```powershell
$enginePin = (Get-Content .ci/project.json -Raw | ConvertFrom-Json).engine.ref
git -C .ci-engine fetch origin $enginePin
git -C .ci-engine checkout --detach $enginePin
```

Read-only environment helpers do not restore or import that dependency. Child
creation refuses a missing policy/API with these preparation instructions before
launching a process. In an existing PowerShell session, the process factory compares
the loaded policy definition with its current file and reloads that policy only when
the definitions differ. Restoring engine files must not leave an older cached policy
in use, and unchanged policy imports must retain their module lifetime. This does not
weaken exact-pin, clean-engine or build-evidence verification.

Organization CI routing and artifact promotion are owned by [Build_UnifiedCI.md](Build_UnifiedCI.md). The project-local reusable builder below remains available to explicit domain qualification workflows. Native PR matrices, scheduled native builds and release-time rebuilds are retired.

## External RedMonitor build boundary

RedMonitor is an independent project. RedSalamander vendors only Client.h and its MIT notice under
ThirdParty/RedMonitor; Dependencies/RedMonitor.lock.json records the exact upstream commit, API and
file hashes and a separate immutable pin for the producer's client commands. Ordinary builds verify
both command hashes before invoking the local verifier and adding the public include directory. The
explicit Tools/Update-RedMonitorClient.ps1 command fetches only those two files. The compatibility
Tools/Restore-RedMonitor.ps1 entrypoint now verifies that local client and rejects viewer requests.

Every first-party native project with ClCompile inputs verifies before PrepareForBuild, including a
direct plugin build that does not reference Common. Resource-only and external dependency projects
are excluded. Real MSBuild controls prove valid direct admission, tampered-header rejection before
admission, and both exclusions. Offline verifier controls stage both exact pinned commands with the
manifest and client bytes, then verify that damaged inputs are rejected without a build, cache or Git on PATH.

The full behavioral receipt closure includes the lock, header, license and local verification tools.
There are no viewer/test/satellite compatibility projects, helper build/staging operations, or helper
runtime artifacts in consumer receipts/packages. RedMonitor owns its own production Release ZIP and
installation. Debug may asynchronously launch an installed production helper from its two standard
locations; missing helpers are harmless. No independent process is terminated. See the consumer
contract in Specs/Core/Core_RedSalamanderMonitor.md. Standalone SDK qualification does not qualify
RedSalamander Preferences, runtime or packaging.


Portable package generation remains an explicit operation rather than an automatic side effect of a sanitizer solution build. A package must use the selected Release architecture and never reuse Debug or ASan binaries.

`build.ps1 -ProductionOnly` excludes the package smoke-test host, so it cannot be
combined with `-Zip`. Use a full tests-disabled Release build with `-Zip`, or the
governed production CI adapter that separately verifies its matching smoke-host receipt.

Production project selection uses the canonical `Get-RSSolutionProjects` inventory's
`SolutionTarget`, including the complete solution-folder hierarchy, MSBuild character
normalization and reserved-entrypoint disambiguation. A short project display name is
not an interchangeable solution target. Unknown/duplicate parents, non-folder nesting,
cycles and colliding normalized targets fail before compilation. Resource satellites
and plugins remain selected; do not remove them to avoid a missing-target failure.
The naming contract follows [MSBuild's solution target rules](https://learn.microsoft.com/en-us/visualstudio/msbuild/how-to-build-specific-targets-in-solutions-by-using-msbuild-exe).

The reusable hosted build limits initial MSBuild fan-out to two workers following an ARM64 Release compiler heap-exhaustion failure. Native compilation remains a required gate; a worker bound does not establish that the previous failure is resolved until the complete profile builds successfully.

On an x64 Windows host, first-party ARM64 projects default to the x64 compiler and
linker host. MSVC otherwise defaults that cross-build to the x86 host, whose address
space can be exhausted during Release whole-program optimization. The early
`Directory.Build.props` default preserves an explicit `PreferredToolArchitecture`
selection and native ARM64 host selection. Consumer profile tests evaluate the real
MSBuild imports for all six profiles and verify that explicit overrides survive.
DxUi restore evaluates that first-party host policy before computing the library fingerprint.
The product's DxUi project reference explicitly forwards the selected host: a property evaluated
inside a consumer project is not inherited automatically by the independent library project.
Identity probing restores the caller's environment on both success and failure. The existing
consumer/archive host-mismatch rejection remains mandatory.
Synthetic restore tests exercise a checkout path whose Git hook paths exceed 260 characters,
matching the governed Full sandbox depth. Their local Git clones enable long paths without
changing global or developer-repository settings; focused runs must cover the same boundary.

Contained process environment overrides distinguish removal from an empty value.
`New-RSProcessStartInfo` and its contained launch callers remove a child key for an
explicit `$null` override, retain a present empty key for `''`, and install exact
nonempty values. Parameter binding must preserve that distinction before converting
non-null values to strings. None of these child overrides changes the caller's
environment. Constructor tests and an actual contained child cover all three states.

The streaming timeout diagnostic reports the PID of the process owned by the
launcher. The timeout regression reads that PID, verifies the one-second budget and
the wall bound, and observes process exit even if the child never reached its first
script statement. The inherited-pipe fixture separately verifies descendant cleanup.

The hosted interactive-entry fixture may give `ContainedProcess` a synchronous, thread-bound
owned-desktop scope. It accepts only `WinSta0\RedSalamander.Test.<32 lowercase hexadecimal digits>`
and sets `STARTUPINFO.lpDesktop` for contained children; it does not switch the input desktop.
Scopes retire in reverse order on their creating thread, including failure paths. The canonical
entry lease and hosted desktop fixture own desktop creation, child-job drain and restoration;
ordinary build, packaging and local launches retain their original desktop behavior.

## Pinned DxUi consumption

`Dependencies/DxUi.lock.json` records the API revision the product has adopted (6) and selects the single `DxUi.lib`
target. The pinned source states its own revision in `capabilities.json`, and the identity probe records it. Restore
requires the two to match, before the library's own dependency restore: a pin that crosses a revision is adopted
deliberately, by adapting the product to the revision's change notes (`CHANGELOG.md` and any pending `Changes/` notes in the library) and then updating the
lock. `Tools/Update-DxUi.ps1` moves only the commit and leaves `apiRevision` alone.
All DxUi-using production projects consume that pin: RedSalamander, RedConfigure, Terminal
and the viewer plugins. ProductUiTests, RedConfigureTests and PerformanceTests2 use the same imports.
The old library and DxUiTests projects are retired. Shared implementation and control tests live
in the canonical DxUi repository; product adapters and their regressions remain in this repository.
Removing legacy files does not complete the runtime/resource gates recorded in I19.
Consumers import `Build/RedSalamander.DxUi.props` and `.targets`; they never enumerate library sources.
The root build restores the exact source with `Tools/Modules/Build/DxUiDependency.psm1`, or developers
can use `Tools/Restore-DxUi.ps1` before an IDE build. Restore owns the repository/platform dependency
lease, contains its native child processes and leaves sibling repositories unchanged.
The source build identity records a separate `producerNativeBuildPolicySha256` for DxUi's `Directory.Build.props`,
`Directory.Build.targets`, native policy includes, and ASan targets. RedSalamander's native targets and forced import
remain in the consumer policy digest. The producer's `NativeBuildPolicyImported` marker selects its policy before
the consumer fallback is reached. Both digests enter the archive fingerprint and the source module's provenance.
Read-only source identity (HEAD, status and public-header tree) and post-checkout status use the existing
contained `Invoke-RSStreamingProcess` boundary, never bare PowerShell native-command invocation.
The private `Invoke-RSDxUiSourceGitCapture` projection resolves the first Git Application, forwards literal
arguments and an explicit working directory, captures stdout/stderr as separate silent line arrays, and
returns the actual child exit code. Status retains `--no-optional-locks` and normal untracked-file checks;
pin, dirty-source and failed-restore rules remain fail-closed. These queries do not delegate artifact-write
authority or alter the parent environment. Canonical child decoding/line normalization is reused; callers
join and trim only the HEAD/tree values. No secondary console window/default-terminal UX is requested;
an inbox console-server association may still exist. This launch-policy guarantee does not identify the
creator of a historical foreground process. Candidate-only guarded Git controls and counterfactual source
guards live in `Tools/Tests/DxUiDependency.Tests.ps1` and `Tools/Tests/TestHarnessSourceContracts.Tests.ps1`.
The captured-Git fixture enters strict test scope and requires one real canonical Script
module resolved in the consumer session, its expected normalized path, and a FunctionInfo
export whose owner is that exact PSModuleInfo by reference. Missing, lookalike, foreign or
ambiguous candidates fail before interception/launch; module GUIDs and Pester proxy ownership
are not loaded-instance identity. All five recorded safe starts remain the independent
behavioral routing proof, with no dependency reimport over the hook.
The same private `Invoke-RSDxUiReadOnlyCapture` backend serves the consumer compiler-host
MSBuild query and the test-local VSwhere/MSBuild metadata probes. It preserves literal
arguments and filesystem working directory, returns actual exit status, and keeps silent
stdout separate from stderr so diagnostics cannot become a compiler-host value or JSON.
The Git wrapper alone resolves the first Git Application. Metadata fixture controls preflight
the actual contained starter before each launch, retain exact job/PSI observations, and
evaluate imports or an owned definition-list target without compiling product code.
Fixture diagnostic retention requires active script-owned audit state and the canonical
containment check for each derived recorder file. An inherited record-path variable grants
no output authority; cleanup restores the prior audit state and environment.
The restore fixture supplies its own synthetic consumer-identity module; these controls do
not execute the pinned upstream identity helper. H8's producer-owned capture/backend closure is
qualified separately by producer validation; fresh byte-verified consumer builds remain pending.
Neither local fixtures nor producer success alone establish complete consumer build-launch acceptance. No hidden
console-server absence, historical creator or foreground-restoration guarantee is inferred.
The clone enables Git long paths twice: a process-level `-c core.longpaths=true` covers `git init`, which copies its
template hooks before the new repository has a configuration, and `clone -c` stores the setting in that repository so every
later git command on the checkout (the clean-source check) works from a deep consumer root. User and global Git
configuration never change. The checkout is sparse (`/*`, `!/Measurements/`, `!/docs/gallery/`, `!/Specs/`): retained
measurements, specifications and gallery sheets are most of the library's tracked files and none of its consumer
interface. Omitted paths are not deletions, so the clean-source check still holds. After checkout the restore requires a
clean status (a checkout can name files it could not write and still exit 0) and the paths restore and build read
(`capabilities.json`, `vcpkg-install.ps1`, `vcpkg-tool.json`, `Tools/ConsumerBuild.psm1`, `Build/DxUi.Consumer.props`/`.targets`,
`src/DxUi.vcxproj`, `include`). A Windows global source mutex coordinates both architectures for the same destination.
Restore verifies a sibling staging checkout and renames it into place atomically, retrying transient sharing violations.
A failure removes only that attempt's stage beneath the guarded dependency root. A restore test from a 160-character root, where a kept library file's
restored path passes MAX_PATH, covers all of it. Long paths do not lift the 258-character Win32 limit on a current
directory, which `git -C` needs, so the checkout directory (the consumer root plus 72 characters) must stay within it: a
root of at most 186 characters.

Before the pinned `vcpkg-install.ps1` runs, the restore prepares the complete vcpkg checkout it restores with,
`<output>/vcpkg-tool` at the repository and commit of the pinned source's `vcpkg-tool.json`
(`Initialize-VcpkgToolCheckout` in `Tools/Modules/Build/VcpkgToolCheckout.psm1`). A fresh tool clone is staged until
the exact pinned worktree is clean. A failed stage is removed and the managed path stays available for retry.
The pinned installer otherwise clones
vcpkg with `--filter=blob:none`, and vcpkg cannot read a partial clone: it extracts each versioned port with `git
read-tree` and `git checkout-index` in an environment that holds only `GIT_INDEX_FILE`, where Git resolves no host, so a
blob left on the server fails the restore ("Could not resolve host: github.com"; first seen on 2026-11-18, when upstream
microsoft/vcpkg de36db0455 moved `vcpkg-cmake` past the baseline's tree). The installer reuses a clean checkout at its
pinned commit, so it never clones. The helper clones completely, completes an earlier partial or shallow clone in place,
refuses a checkout of another repository and deletes nothing. It is the byte-identical copy every DxUi consumer keeps and
calls Git directly, so it runs in the same contained, logged child process as the pinned installer. It becomes
unnecessary once the DxUi pin holds the library's own complete-clone installer, and moves with the shared toolchain
tooling (RedHome convergence CV-5-07).

Separate platform properties select an output fingerprint containing source/API, compiler host and
compiler/linker/MSBuild/SDK identities, CRT family and STL annotation policy. RedSalamander explicitly
sets `DxUiDisableStlAnnotations=true` to match its ordinary vcpkg C++ dependencies; ASAN heap/stack
instrumentation remains required. Debug, Release and ASan Debug on x64/ARM64 are the target matrix.
The output directory under `.build/dependencies/DxUi` is the fingerprint's first 16 hexadecimal
characters (64 bits), which keeps the nested vcpkg tool, build-tree and archive paths short. It is a
lookup key only: `DxUi.identity.<Platform>.json` and every module sidecar retain the full SHA-256
fingerprint, and provenance rejects a linker command that names any other archive path.

The tracked lock participates in existing source and project-graph identities. A modified managed
source fails snapshot acquisition; missing or dirty source prevents build-receipt reuse. Successful
builds verify the actual linker command names the selected archive, reject a legacy archive in that
module, and produce `<module>.DxUi.json` with source/header/archive/toolchain/module identities.
These sidecars belong to the module's existing attested runtime closure. This extends existing build
evidence without introducing a new qualification schema.

Builds request one advisory about newer main with green DxUi CI. Lookup failure does not fail a valid
fixed-pin build. The maintainer updates the lock and adapters on a product branch, runs product tests,
and submits the ordinary PR. Library defects are fixed upstream before repeating that consumer loop.
The build adapter shows a newer main revision without a completed successful validation in red and a
validated update in yellow; other advisory states use dark yellow. A validated update prints the normal
`Tools/Update-DxUi.ps1` command and its `-UpdateOnly` alternative on separate yellow lines. Coloring communicates
advisory severity only and never changes the selected pin or build result.
`Tools/Update-DxUi.ps1` implements the normal branch update: it accepts only a current `main` commit with successful
completed DxUi CI, atomically changes the lock, and runs the Full suite. `-UpdateOnly` skips that local suite only
when equivalent product validation completed in another environment; neither mode auto-commits, and a local validation
failure retains the changed lock for diagnosis.
Rollback reverts the complete adoption change and uses the retained previous product package.
Before merging or releasing a consumer upgrade, publish the tested library commit to
the public DxUi repository and verify restore without a local Git URL rewrite. Local
qualification of an unpublished commit does not establish that a clean remote consumer
can fetch it. Library publication and product merge/release remain explicit lifecycle actions.
The [I19 checklist](../Plans/Done/DxUi_SharedLibraryAdoptionAndReleasePlan_2026-09-09.md) records actual
qualification; a declared configuration or library test pass does not qualify a product or native ARM64.

This specification defines the compiler identity used by official RedSalamander builds
and the evidence every build artifact must retain. It is authoritative for CI and
release builds; a developer may use another compatible installed toolchain locally,
but local success does not replace official identity evidence.

## Pinned bootstrap packages

The root `restore.ps1` verifies the pinned RedMonitor client, prepares the selected DxUi profile,
and restores the architecture's vcpkg inputs through the managed tool and registry bootstrap.
The default target is x64 and the default DxUi configuration is Debug. The standalone
`vcpkg-install.ps1` also defaults to x64 and accepts explicit `-Platform All` for both triplets.
An interrupted repair requires an explicit single architecture and `-Clean -RepairInterrupted`.

Official GitHub Actions jobs install reviewed Chocolatey package versions rather than
accepting the mutable latest package:

- `visualstudio2026buildtools` version `118.8.1`;
- `visualstudio2026-workload-vctools` version `1.0.0` for normal CI builds;
- `visualstudio2026-workload-universalbuildtools` version `1.0.0` for release builds
  that produce the complete x64 and ARM64 package matrix.

A version change is a reviewed dependency update. The build must fail before
compilation if installation, discovery, or identity collection fails; silently falling
back to another Visual Studio installation is forbidden in official jobs.

## Recorded identity

`BuildEvidence.psm1` resolves the effective toolchain through MSBuild before compilation
and constructs the one canonical
[`ToolchainIdentity.schema.json`](ToolchainIdentity.schema.json) record used locally and
in CI. It binds the selected platform and VC/Windows SDK versions plus file name, size,
version where available, and SHA-256 for the actual MSBuild, compiler, linker, and
resource compiler. It also binds representative SDK bytes from `Windows.h`,
`kernel32.lib`, and `ucrt.lib`. The portable record intentionally contains no absolute
checkout or installation paths.

The reusable workflow resolves this canonical digest before dependency-cache lookup and
includes it in the vcpkg and Terminal runtime cache keys. `build.ps1` resolves the same
record, publishes it as
`.build/<platform>/<configuration>/toolchain-identity.json` after suspending the mutable
receipt pointer, and includes that file in the successful receipt output set. The digest
is therefore identical authority for cache selection, local receipt identity, portable
attestation, reusable-workflow output, and the uploaded record. A missing tool/SDK input,
schema-invalid record, changed byte seam, or digest mismatch fails before product output
is accepted. Vcpkg source/tool pins and Terminal runtime inputs remain separately bound
receipt identities rather than being duplicated in this record.

RedSalamander does not claim bit-for-bit reproducibility solely from this record; it is
an auditable provenance boundary for diagnosing and approving drift.

## Update procedure

1. Pin the proposed package versions in every official workflow that installs them.
2. Review the vendor/package release and the resulting compiler, MSBuild, SDK, and
   vcpkg identity records.
3. Run the complete Debug and Release build/test matrix, including x64 and ARM64 release
   packaging where applicable.
4. Update this specification and workflow policy tests in the same change.
5. Retain the successful identity artifacts with the CI run used to approve the update.

Floating `latest` compiler bootstrap packages and hand-written identity summaries are
not accepted evidence.

## Build diagnostic presentation

`Tools/Modules/Build/MSBuildInvocation.psm1` uses one diagnostic-header classifier
for captured-log counts and replay colors. Follow the
[MSBuild diagnostic format](https://learn.microsoft.com/en-us/visualstudio/msbuild/msbuild-diagnostic-format-for-tasks):
origin may be blank, subcategory and code are optional, and category is the
case-insensitive, locale-neutral `warning` or `error` regardless of the process
culture or localized message text. A code is a non-space token, not necessarily
a letter-plus-number identifier. Accept normal Windows/UNC source paths and the
console's numeric project-node prefix.

Classify only the anchored header, never another diagnostic-looking phrase inside
its message. Ordinary compilation filenames, incomplete headers and numeric
`Warning(s)`/`Error(s)` summaries do not count. Counts represent captured diagnostic
lines, not deduplicated event identities. Warnings are yellow and errors red;
explicit stderr presentation retains its red fallback. An unavailable log is
reported as unavailable, not as zero diagnostics. This presentation does not change
MSBuild's exit status or turn a warning-bearing run into zero-warning qualification.

## Terminal-engine checkout-invariant text inputs

Terminal-engine governance and reproducible-runtime tooling use byte-exact SHA-256
identities for tracked text. `.gitattributes` therefore pins the complete frozen
governance surface, Terminal-engine tools/tests, the private-runtime patches, and
notice inputs to LF. Adding a raw-byte identity input requires adding it to that exact
LF surface in the same change. A Windows `core.autocrlf=true` checkout and an LF
checkout must produce identical identities and pass the same transition, fixture,
ABI, archive, and closeout tests.

The Ghostty private-runtime builder additionally converts its patch and notice inputs
to UTF-8 without BOM with LF line endings before hashing or copying them. This
normalization is part of the schema-5 build identity; worktree bytes or the current
locale are never accepted as an implicit dependency identity.

The reusable-build Terminal cache key MUST include the thin runtime wrapper, the
Ghostty lifecycle module and its complete direct/indirect helper closure, the
canonical Ghostty product lock and schema, the current private-runtime patch, the
complete notice-input set, and `RuntimeDependencies.props`.
This includes `ArtifactOperationLock.psm1` for closed-package path guards and
`DxUiDependency.psm1`/`ProcessStreaming.psm1` imported by canonical JSON validation,
and `MSBuildInvocation.psm1` imported by the dependency owner.
`Get-RSGhosttyRuntimeIdentityInputPaths` owns that exact closure and
`ReleaseWorkflowPolicy.Tests.ps1` compares it with the workflow key; adding or
removing a behavioral input
requires changing both in the same review unit. `BuildEvidence.psm1` hashes that same
complete closure for `ghostty_runtime_identity`; the obsolete nonexistent
`TerminalEngine.lock.json` path is never an identity input.

## Version-state coordination

`RSWriteVersionOverrideHeader` writes its generated header only when the complete
content changes. An ordinary build reusing the same saved context must preserve
the existing header timestamp and MSBuild dependency freshness. A changed build
number, description, internal name or original filename still updates that header
and invalidates its C++/resource consumers normally. This does not skip version
allocation, alter version bytes or permit reuse of an incompatible build receipt.
The native build-policy control executes the actual header task with a synthetic
incremental compile marker, proves stable and changed inputs, and rejects the
original always-rewrite counterfactual without compiling product code.

`.build\version\current-version.json` and `local-build-counter.txt` are shared
repository state. The semantic `Resolve-RSVersionContext` operation owns the
exclusive repository-local `.build\version\version-state.lock` file lease while it validates saved state, reuses or allocates
the build number, constructs the requested context, and atomically persists it.
`Read-RSVersionContext` provides a locked, validated diagnostic snapshot, and
`Get-RSVersionStatePath` exposes only the canonical state path. Raw unlocked
state, counter, lock, and save primitives remain private module implementation.

The counter and current context are published through a unique same-directory
temporary file followed by atomic replace or move. An interrupted writer must leave
the prior complete file or no file, never a partially written final path. Malformed,
wrongly typed, out-of-range, or incomplete saved state fails closed instead of
resetting or guessing a value. The exclusive file handle coordinates Windows
sessions and aliases of the same physical checkout; process termination releases it
automatically. The lease is short-lived and MUST NOT span MSBuild or another native child.

Saved context is local reuse state, not proof that a particular artifact profile
completed successfully. `New-RSVersionContext` is therefore a pure constructor for
an explicit positive build number and requested configuration/platform; it performs
no shared-state I/O. ZIP packaging and Winget manifest generation require the
explicit build number or complete version they consume; `build.ps1` passes the
version already resolved for its compiled profile.

### Build evidence authority (Operation Startrail implemented)

[`Operation_Startrail_TrustedIncrementalValidationAndResumableFullEvidence_2026-08-13.md`](../Plans/Done/Operation_Startrail_TrustedIncrementalValidationAndResumableFullEvidence_2026-08-13.md)
records the completed implementation history. The active receipt and validation contracts
live in this specification and `Testing_RunEvidence.md`; the completed
[`cross-domain remediation`](../Plans/Done/CodeReview_CrossDomain_Remediation_2026-08-10.md)
records the `L4-BUILD-01..08` and `L4-STAR-01..16` review repairs without
remaining an active authority. Existing profile locks, containment rules,
exact-path blocking diagnostics, and no-kill ownership policy remain authoritative.

`build.ps1` computes the canonical base/index/worktree source snapshot and
toolchain/project/runtime identities before MSBuild. It resolves the effective test
surface once, passes the exact `RSBuildEnableTests=true|false` value to every project,
and binds that value into receipt identity. Debug and ASan Debug default to test-enabled;
Release defaults to production/test-disabled, and an explicit caller override is honored
in either direction.

After native MSBuild completes, the root build captures DxUi module provenance,
declared artifact hashes/sizes, effective test surface and launch summaries before
portable ZIP staging. ZIP staging MUST NOT rebuild native project references or
change the captured native outputs. Capture and publication require uniform manifest test-surface
values through `Test-RSBuildArtifactManifestTestsEnabled -RequireUniform`; mixed
surfaces fail rather than appearing production-disabled. Distributable flows also
reject an entirely test-enabled final manifest.
Before publishing the receipt, the build verifies that ZIP staging left the captured
native closure, provenance and test surface unchanged. A successful compiler or
packager exit is insufficient when the final files differ from the receipt. The
receipt binds the actual final native bytes and newly produced ZIP package; it never
reuses stale hashes or silently rebinds an already published receipt.

`RSBuildCompilerDebugInformation` is an invocation-wide, receipt-bound build input with
exact values `ProgramDatabase` (the default) or `Embedded`. `Embedded` maps first-party
C++ compilation to `/Z7`, keeping compiler debug records in object files while preserving
normal final linker PDB output. `ProgramDatabase` preserves the normal profile policy, including
Debug Edit and Continue; Release and ASan Debug use the compiler PDB format. Embedded mode updates
existing `ClCompile` items as well as defaults so explicit ASan metadata cannot silently retain `/Zi`.
Real MSBuild evaluation controls cover every compile item in representative Common, plugin, app and
test projects across all six profiles and both policies, including the exact shared-TU `/MP` exception.
The Full validation runner uses this mode only for the
test-enabled full-profile build, its nested artifact-writing deployment tests and post-writer re-attestation,
where a complete Rebuild
must coexist with disjoint worktree builds without sharing MSVC's process-global compiler-PDB service.
Nested writers reuse `Get-RSBuildEnvironmentOverrides -Suite Full`; they must not reconstruct only
the test-enable flag or silently change the selected compiler debug-information mode.
MSVC 14.51 has a separate `/Z7` + `/MP` internal-compiler failure in the shared,
template-heavy `Common/SearchTextHelpers.cpp` translation unit. Embedded-mode builds
therefore compile that one translation unit without `/MP`; solution, project, and all
other translation-unit parallelism remain enabled. This is a narrow compiler workaround,
not permission to serialize the profile or disjoint worktrees.
Unknown values fail before MSBuild, and the selected value participates in receipt
compatibility.

The ordinary-profile policy auditor explicitly selects `ProgramDatabase` in each child
MSBuild metadata query. It MUST still require Debug `/ZI` and ASan Debug `/Zi` when the
calling Full runner has `RSBuildCompilerDebugInformation=Embedded`. This query isolation
MUST preserve the caller's environment and retain the independent broken-profile controls;
it does not change the receipt-bound format of the actual Full build.

CI's process-local `CL=/I...` injection applies to pinned DxUi project references as
well as application projects. The pinned-policy binding MUST append the matching
`VCPKG_INSTALLED_DIR` / `VCPKG_DEFAULT_TRIPLET` include root to evaluated
`ExternalIncludePath`, preserving the existing MSVC/SDK roots. It MUST NOT suppress
the corresponding warning codes in first-party sources. Real compiler controls prove
the dependency-header warning before classification, its removal afterward, and continued
rejection of a first-party warning by the zero-warning build gate.

Post-build CI matrix validation MUST resolve the pinned SDK through
`Get-RSDxUiSourceIdentity` before executing its validator. The 16-character source
directory is only a locator; the existing resolver verifies the complete Git HEAD,
clean checkout and public-header tree. CI MUST NOT reconstruct a 40-character folder
from the lock. A real child-process regression executes the workflow's gate from a
foreign working directory against the normally restored source.

When `RSBuildEnableTests` is false, projects beneath `Tests/` are evaluated as
no-output utility nodes, except the receipt-bound `PluginContractTests` package-smoke host
described in `Specs/Installer/Installer_PortableZip.md`. That host is also compiled without
test hooks and is never shipped. A production Release build must not compile a test-enabled
executable against libraries that omit its hooks. When the value is true, test projects
retain their declared application/library types. Individual
projects MUST NOT override `RSBuildEnableTests`; mixed test surfaces inside one build graph
invalidate both ABI assumptions and receipt truthfulness.

#### Distributable test surface

A test-enabled (`ENABLE_TESTS`) build MUST never be distributed, whatever its configuration.
Use `build.ps1 -EnableTests` to request the test surface explicitly, including in Release. The shared scoped
build calls this switch. It refuses an explicit contradictory `RSBuildEnableTests` setting or `-ProductionOnly`.

Test-enabled Release remains valid for validation (Full keeps `RSBuildEnableTests=true`), but
its outputs are never package inputs. Every distributable path builds with
`RSBuildEnableTests=false` and fails closed rather than packaging a test surface:

- `build.ps1` refuses `-Zip`, `-GenerateWingetManifest`, and
  `-OfficialRelease` before any build when the effective tests setting would be true: the
  process `RSBuildEnableTests` is `true`, or it is unset and the configuration is not Release
  (whose default is tests on). Portable packages are staged only from a Release profile
  built with `RSBuildEnableTests=false`.
- The reusable build workflow fails a call that requests `official_release` together with
  `run_full_tests` or a configuration other than Release; the unified production adapter builds Release and never
  requests `run_full_tests`.
- `Common/VersionInfo.rc` stamps every test-enabled first-party executable and DLL with
  `VS_FF_SPECIALBUILD` and the version string `SpecialBuild` =
  `RedSalamander.TestSurface=ENABLE_TESTS`. A production build carries neither.
- Native test-only entry points use reserved, case-sensitive export names: a name containing
  `SelfTest` or `ForTest`, or a C name that starts with `RedSalamander` and continues with
  `Test` or `Debug` (`SelfTest|ForTest|^RedSalamander\w*(Test|Debug)`). Production exports
  MUST NOT use these forms. `Tools/Tests/ReleaseWorkflowPolicy.Tests.ps1` holds the reviewed
  production export list and fails on any other first-party C export (`__declspec(dllexport)` or
  `PLUGFACTORY_API`) outside the reserved forms. The version marker is the primary guard: it
  covers every first-party binary, including `Common.dll`, whose `COMMON_API` C++ exports the
  export-name scan does not review; the scan is defense in depth for C entry points.
- `Tools/Modules/Packaging/ReleaseArtifactPolicy.psm1` parses each packaged PE image without
  loading it and rejects the version marker, any reserved test export, and any malformed image.
  Release portable ZIP staging, `build.ps1` package outputs, and the release workflow's final
  artifact gate run that check. Debug portable ZIPs are diagnostic, are never published, and
  would fail the release gate.

For C++ projects, the evaluated `LibraryPath` used to materialize the build child's
`LIB` environment MUST omit nonexistent directories. Missing optional
ATL/MFC or .NET SDK directories cannot satisfy the linker and otherwise cause the
Roslyn inline-task compiler to repeat CS1668 for every project.

Each invocation uses a unique artifact-manifest root. Every built first-party application
or DLL declares its target path and effective test surface. The shared runtime dependency
manifest supplies each project's staged runtime inputs. Receipt outputs and runtime closures are derived
from the current declarations. A
full-solution build rejects an undeclared executable or DLL in the selected output profile.
A targeted build may coexist with unrelated pre-existing files, but it MUST NOT attest
them. This prevents stale or removed binaries from bootstrapping into new authority.

`build.ps1 -ProjectNames ViewerText,ProductUiTests` selects native projects by their
unique solution names, deduplicates case aliases, and evaluates their union in one
solution invocation. Resolve folder-qualified and reserved MSBuild targets through
`BuildProjectSelection.psm1`; caller strings are never concatenated as target syntax.
Build/Rebuild/Clean retain the same union and the existing profile/dependency locks.
Partial rebuilds cannot repair contamination that requires a full-solution rebuild.
ProjectNames cannot accompany ProjectName, ProductionOnly or release/package actions.
An omitted, empty or null optional project union preserves the ordinary full or
single-project artifact selection. Normalize it before inspecting its cardinality;
PowerShell pipeline unrolling must not turn a successful legacy targeted build into
a receipt-publication failure. Nonempty mixed or unknown selections still refuse.

The receipt target is `selected-projects`, with the canonical explicit project paths
in `project_selection`. Artifact capture requires an output declaration for every
selected project and records the complete observed dependency/runtime union through
the existing manifests. Missing staged inputs refuse publication; unrelated leftover
outputs confer no authority. A selected receipt never becomes a solution receipt.
Artifact readers must explicitly request the exact project selection and consumed
paths before admitting selected receipts; all recorded bytes and transitive closure
remain verified. A default reader, Full/PR/CI qualification and packaging retain their
full-solution requirement. The selftest-only All/Compare/Commands/FileOps routes use
the exact RedSalamander union, including its evaluated plugins/resources/runtime
dependencies. Affected mode may select a union before compilation only when the
governed impact decision is targeted and every selected native entry has its reviewed
producer binding. Unknown/shared inputs, artifact writers, script artifact reads
without an explicit closure, or absent/unresolvable producer bindings retain the
full build. A fresh workspace barrier after compilation must match the planning
snapshot before narrowed execution. Fresh Full, exact Resume, PR/CI and final
qualification retain their full-solution gate. Expected native paths must appear
in the receipt even when the actual file is missing; missing paths cannot disappear
from admission through a filesystem-existence filter.

Historical artifact manifests can carry vcpkg write-tlog entries in two forms: legacy `applocal.ps1` destination
paths already beneath the selected output profile, and built-in `z-applocal` source paths
beneath the repository's canonical `.build/vcpkg_installed/<platform>/` root. A source
entry resolves only to the same-named deployed file beside that project's declared target.
Arbitrary external sources, reparse source files, and missing or reparse deployed outputs
fail closed; the dependency source itself is never admitted as a receipt artifact.

Shared output directories do not confer project-local cleanup ownership. For first-party
C++ projects, dependency DLLs beneath `OutDir` are shareable; only the exact current
`TargetPath` and files beneath that project's private intermediate directory retain
ordinary DLL cleanup ownership. `Directory.Build.targets` migrates old file-list caches
before `CoreClean` and filters both prior/current lists after
`_CleanGetCurrentAndPriorFileWrites`. This ordering covers incremental orphan cleanup,
write-recording, and late vcpkg link-skipped registrations without depending on vendor
hook import order. A consumer Clean MUST NOT delete another project's deployed runtime,
including when the DLL is in use. Do not suppress MSB3061, disable runtime copying, or
serialize the solution to conceal an ownership error.

Obsolete shared DLL removal remains explicit in `RuntimeDependencies.props`; a full
receipt still rejects undeclared surviving binaries. The guard neither attests stale
files nor deletes dependencies by guessing ownership from an old consumer history.
Real MSBuild cleanup fixtures in `Tools/Tests/BuildRuntimeClean.Tests.ps1` exercise old
and new histories, incremental and explicit cleanup, locked files, path normalization,
test-disabled transitions and a non-first-party control. They run in the
`RequiresBuildToolchain` lane with all fixture data beneath the marked test root.

The central runtime-dependency manifest also owns application-sibling runtimes. A
dependency whose `OutputRoot` is `BuildOutput` is copied beside the owning executable
after its build and is attested in that executable's receipt closure.
`RedSalamanderSearchService.exe` and `sqlite3.dll` are the current required pair. Staging
and cleanup ownership are separate obligations: copying after one project's Build cannot
protect against a different project's later Clean; the shared-history guard above does.

The same ownership rule applies to Visual C++ `CoreCppClean`. Its native cleanup task
MUST exclude other projects' DLLs in the shared output directory while retaining cleanup
of the exact current target and private intermediates, including when a test project
becomes a production Utility node. Common MSBuild `CoreClean`/`FileWrites` coverage alone
does not qualify this path; build-toolchain tests also execute the installed native C++ task.

For `ASan Debug`, the shared build target MUST copy the platform-specific
`clang_rt.asan_dynamic-*.dll` before writing application artifact manifests and MUST
declare that exact staged file as a runtime dependency. Full-profile receipt publication
therefore attests the sanitizer runtime and includes it in each ASan application closure;
an untracked or missing sanitizer DLL fails closed instead of being accepted from PATH.

A tests-disabled production profile still builds `PluginContractTests.exe` without
`ENABLE_TESTS` as the non-shipping portable-package contract host. The full-profile
receipt must attest that executable together with the shipping inputs. All other disabled
test projects are utility nodes. Every disabled test clean path, including the retained
`PluginContractTests` application, deletes only its own project-named outputs; it must not
replay app-local dependency entries retained from a prior test-enabled build because those
DLLs may be shared shipping dependencies.

The build removes the mutable success pointer before mutation, forces the selected target
through `Rebuild` when no compatible receipt exists, checks that source did not change
across every selected build/package operation, hashes the declared outputs, and publishes
a schema-valid receipt only after the complete command succeeds. A compatible receipt
permits normal incremental MSBuild, but every new success republishes actual post-build
bytes.

The canonical `toolchain-identity.json` is a governed receipt output, not workflow-added
metadata. Its canonical JSON digest must equal `toolchain_identity_digest`, and its file
bytes must also match the ordinary receipt artifact size and SHA-256.

Receipts are canonical, content-addressed records under
`.build\<platform>\<configuration>\receipts\` plus the atomically replaced
`build-receipt.json` pointer. Targeted and full records coexist. The shared verified loader
recomputes `receipt_id`, loads `receipts/<receipt_id>.json`, validates both records, and
requires the mutable pointer to be byte-for-byte and semantically identical to the
immutable record. Artifact IDs and paths are unique case-insensitively, every artifact ID
is derived from its governed path, and every non-empty runtime closure refers only to
attested outputs and includes its own artifact. Receipt identity excludes timestamps,
duration, original checkout spelling, and absolute diagnostic paths while binding the
source snapshot, requested target/arguments, effective test surface, toolchain, project
graph, runtime dependency identity, output sizes/digests, and declared runtime closures.
Any missing, malformed, incompatible, aliased, reparse-routed, semantically inconsistent,
or byte-mismatched artifact fails closed.

Repeated successful publication with the same complete governing identity is idempotent.
The candidate must pass complete canonical-object/schema and receipt-semantic validation,
including excluded timing and diagnostic fields. The existing record must independently
pass the canonical reader and the same semantic checks. Compare the complete canonical
governing projections, not only receipt IDs or projection hashes. When they match, retain
the first immutable record and atomically republish that exact canonical record to the
pointer; do not replace its original timestamps, duration or diagnostic path spelling with
the later candidate's metadata. Actual later build intervals remain in their build logs.
First publication uses create-only record I/O, so a concurrent winner causes failure rather
than replacement. Malformed/noncanonical stored bytes, invalid candidates or different
governing projections fail before pointer mutation. `Read-RSBuildReceipt` retains its full
record and byte-for-byte pointer equality check; idempotency grants no artifact, source,
profile, portable or qualification exception.

When an official workflow builds in one job and tests a downloaded artifact in another,
the producer first revalidates every receipt output's regular-file status, size, and
SHA-256, verifies the receipt-bound canonical toolchain record, then copies exactly those
verified outputs into a unique `.build\PortablePayload\<id>` staging root. The only
producer-added file is the schema-validated `portable-build-attestation.json`; arbitrary
files found by scanning the live build output are never admitted. The artifact upload
reads this staged root rather than the mutable build-output directory.

The producer emits the attestation and toolchain digests as reusable-workflow outputs.
The consumer accepts the downloaded payload only for the exact repository, workflow,
run, attempt, producer job, source commit/snapshot, platform, configuration,
control-plane attestation ID, and toolchain digest. It rejects absolute path authority,
reparse paths, missing/tampered files, extra unmanifested payload, and any post-download
staging not present byte-for-byte in the manifest. It also validates the downloaded
toolchain record against its schema and attested digest. Only then may it rebind
repository-relative paths and publish a local receipt. A local receipt containing
absolute checkout paths is never portable CI provenance.

`Run-AllTests.ps1 -SkipBuild` requires a verified, test-enabled, full-solution receipt for
the exact source snapshot/profile and rehashes every attested output before launching a
test. After constructing the selected CI or Full plan, the runner also requires every
file-backed executable or plugin beneath the build profile to be present in the receipt's
declared closure. The same complete-plan check runs after an artifact writer rebuilds and
re-attests the profile. Path existence alone is never build authority.

Full's `RequiresBuildToolchain` deployment writer is profile-scoped. The runner supplies
the selected platform/configuration explicitly, suspends that profile's receipt before
the writer can delete bytes, and permits the writer to lock, remove, and rebuild only
`.build/<platform>/<configuration>`. Re-attestation republishes a verified receipt for
that same profile before any artifact reader is admitted. Release and ARM64 validation
must never mutate x64 Debug as a hidden side effect.
The nested deployment build uses the same bounded MSBuild fan-out as the Full suite and
a finite 60-minute compiler-operation guard. Real output removal, restaging assertions,
and receipt checks remain in force; the guard does not change product performance budgets.
The [hosted calibration record](../TestRuns/Hosted/Validation/2026-11-02_164125/README.md)
retains the completed initial build timings and interrupted targeted-build outcomes.

Later Startrail affected/resume phases do not change build authority until their own
normative activation gates land. A plan checkbox alone does not activate those modes.
The runner may bind the receipt ID and its declared output/runtime closure into an entry
fingerprint, but that fingerprint cannot widen the receipt's target/profile authority.

## Local artifact-operation coordination

Builds and tests that can read or replace compiled artifacts MUST coordinate by the
normalized repository root, platform, and configuration. The canonical scope is
`<repo>|<platform>|<configuration>`; target, project, and suite names are diagnostic
metadata and MUST NOT subdivide that scope. Every production caller of
`ArtifactOperationLock.psm1` MUST supply a valid platform and configuration. An
unscoped repository lock is compatibility/test infrastructure only and is not an
acceptable lock for a new artifact-mutating caller.

Operations for the same scope are exclusive from acquisition through their final
artifact read, result archival, or disk audit. Different platforms, configurations,
and worktrees use independent artifact roots and MUST NOT be blocked merely because
another RedSalamander build or test exists. A narrower shared-resource lock is
required before a future build step writes state outside its profile-specific output
and intermediate roots; broadening the artifact lock to every profile is not the
default remedy.

The current reviewed exception is
`.build\vcpkg_installed\<platform>\<triplet>`, plus the mutable vcpkg metadata
beside that triplet beneath the same platform root. x64 and ARM64 MUST use separate
install roots because manifest installation can purge packages through the root's
shared `vcpkg\status`; triplet subdirectories alone are not an isolation boundary.
Every configuration for one platform shares its platform root. MSBuild phases and
direct vcpkg installation therefore hold a second repository/platform dependency
lock while they can read or write that root. This lock does not include configuration and
must detect residual build tools for the same platform regardless of their
configuration. It is not held by test execution, sandbox work, reporting, or a
build for the other platform. An install that targets both triplets acquires the
x64 and ARM64 dependency scopes in a stable order before any clean/delete/merge.
An explicit custom triplet is accepted only when its name begins with `x64-` or
`arm64-`; any other architecture has no reviewed platform lock mapping and MUST
fail before staging or canonical install state is changed. Residual-process
matching MUST apply that same prefix mapping to `vcpkg`, compiler, and linker
command lines that reference the platform-scoped canonical root or custom staging triplet paths; process
name alone, another repository, or the opposite architecture is not evidence.

The build stages its managed executable-tool checkout under
`.build/vcpkg-tool`, matching the generated-output boundary used by source
snapshots. The checkout must not appear as an untracked nested repository at
the product root. Its executable and manifest pins remain separately verified;
the source-integrity check must not gain an exclusion for a root `vcpkg/` checkout.

Initialize-RSVcpkgToolContext owns pinned bootstrap for both local and hosted builds.
It verifies the Git identities and tools schemas, checks each managed checkout and
reuses the executable after verifying its recorded hash and tool commit. It preserves
incomplete checkouts and compatible downloads and holds the provisioning lock only
while validating or provisioning the tool. Ports installation uses the same repository
installer locally and in CI. The workflow cache includes the managed registry downloads.
The historical paired-build environment helper retains its legacy integration options
for an older side. Current hosted jobs request only the runtime search path.

The `vcpkg-tool.json` executable revision and `vcpkg.json` `builtin-baseline`
remain independent identities. When a caller materializes them as separate
checkouts, `vcpkg-install.ps1 -VcpkgExe <tool> -VcpkgRoot <registry>` MUST preserve
the executable identity check and pass the registry checkout through vcpkg's
explicit `--vcpkg-root` option. Setting `VCPKG_ROOT` does not satisfy this contract
because vcpkg ignores that environment variable when its executable is already
inside a valid checkout. An explicit registry root must contain both `ports` and
`versions` before dependency mutation begins. Its Git history must also contain
the versioned port trees referenced by the selected baseline/overrides; having
those directories in a shallow checkout alone is insufficient. Materialize the
required history (or unshallow that exact pinned checkout) and retain its locked
HEAD before retrying the normal installer. Before bootstrapping or installing,
CI MUST read `scripts/vcpkg-tools.json` from both pinned commits and require the
executable commit's positive `schema-version` to be at least the registry
baseline's positive `schema-version`. A manifest-baseline update that raises this
schema therefore also updates `vcpkg-tool.json`; an older executable fails with a
pin-specific diagnostic before dependency mutation.

A caller that materializes only one checkout supplies the version database from
that working tree while `builtin-baseline` is still resolved through git. The two
pins must then name the same commit: a baseline newer than the checked-out tool
commit selects baseline default versions whose exact entries are absent from the
on-disk `versions` database, and vcpkg fails with `no version database entry`. A
lane that needs the pins to diverge MUST materialize the baseline as a separate
registry checkout and pass it through `--vcpkg-root`.

Every auxiliary Git checkout a lane materializes (the executable tool, a ports
registry, or a combined checkout) MUST live beneath an excluded path such as
`.build`. An untracked nested repository elsewhere in the workspace is reported by
Git as a single directory entry and fails repository identity before MSBuild runs.

The selected registry must also contain an exact version-database entry for every
object-form manifest dependency that declares `version>=` and every exact manifest
override. The governed local installer validates those constraints before it
acquires dependency locks, creates a staging directory, or invokes vcpkg. A
dependency-floor or exact-pin change and its compatible `builtin-baseline` update
are one review unit; CI and clean machines MUST fail with the missing port/version
diagnostic rather than inheriting a package from a populated local install root.
When source behavior is audited against one dependency version, `version>=` alone
is insufficient because the baseline may select a newer default; the manifest MUST
also carry an exact override until that behavior is re-audited.

In this repository `builtin-baseline` and the `vcpkg-tool.json` commit name the same vcpkg commit; no reviewed
divergence is recorded. The offline pin contract (`Tools/Tests/VcpkgInstallSafety.Tests.ps1`, "Vcpkg dependency pins")
fails when the two differ, unless that exact baseline and tool pair is added to its reviewed-divergence table and to this
section. It also fails when a direct `version>=` floor exceeds the exact override of the same port (vcpkg silently builds
the override, so the manifest would advertise a version never built), when the `aws-sdk-cpp` override is not paired with
its audited `aws-crt-cpp` override, when the Dependabot rules below are removed, and when a floor or override has no
exact entry in the immutable `vcpkg.json` `builtin-baseline` version database.
The two offline data cases materialize only the required files from that exact Git commit into an owned TestSandbox
fixture during execution, verify every materialized blob, and do not qualify executable checkout or bootstrap state.
Git reads disable lazy fetching. Missing local commit/tree/blob objects remain explicit prerequisite skips; materialization
or content mismatches fail. The native terminal policy still rejects these skips as incomplete qualification.

Dependabot's vcpkg feed MUST NOT move these audit-gated pins. It ignores `github.com/microsoft/vcpkg` (the
`builtin-baseline`), because it proposes the newest release tag, which can be older than the commit both pins name: it
proposed exactly such a downgrade on 2026-09-14 (#98) and 2026-10-05 (#111). It ignores `aws-sdk-cpp` and `aws-crt-cpp`,
which move only together as the re-audited exact-override pair (see the AWS paragraph below and
[FileSystem_S3.md](../FileSystem/FileSystem_S3.md)). A dependency change merges only with a green CI build, including
when CI cannot start.

Dependabot also MUST NOT propose any other vcpkg port update. It cannot move the baseline together with a port floor, so
a floor it raises is absent from the pinned baseline and the PR is unmergeable on its own: #111-#113 did exactly that and
#117 (`sqlite3` `3.53.4#1` to `3.53.4#2`) repeated it after the ignores above landed. `.github/dependabot.yml`
therefore carries an unrestricted wildcard ignore (`dependency-name: "*"`, no `update-types` or `versions`) under the
`ignore:` list of its vcpkg block, and the offline pin contract fails without it. The wildcard ignore is the required
mechanism: the vcpkg block itself stays declared (the pin and core-stack group contracts check it), and
`open-pull-requests-limit: 0` is not a substitute because GitHub applies it to version updates only, while ignore rules
also cover security updates.

Updating vcpkg dependencies is therefore a manual, single reviewed change:

1. Choose the target vcpkg commit. Move `vcpkg-tool.json` (executable revision) and `vcpkg.json` `builtin-baseline`
   to that same commit together, since a newer baseline can require a newer tool schema.
2. Raise the affected `version>=` floors and exact overrides in the same change, keeping every floor at or below its
   override, and keep the `aws-sdk-cpp` and `aws-crt-cpp` overrides on an audited pair. Moving that pair needs the
   re-audit described in the AWS paragraph below and [FileSystem_S3.md](../FileSystem/FileSystem_S3.md).
3. Prove availability with the governed installer gate: `vcpkg-install.ps1` against the new tool and baseline on a clean
   restore, and the offline pin contract (`Tools/Tests/VcpkgInstallSafety.Tests.ps1`), which checks each floor and
   override against the immutable builtin-baseline version database; those data checks do not attest a live executable checkout.
   Their offline object reader may reuse the existing DxUi consumer output's vcpkg object store through the
   canonical resolved-output helper after checking the complete dependency source pin, output identity and pinned
   microsoft/vcpkg origin. The store's active checkout is not the baseline authority: the exact requested
   RedSalamander baseline, tree and blob IDs must be present and verified without fetching or moving refs.
4. Merge only with a green CI build.

The governed installer pins every triplet it builds to the Visual Studio installation and the default MSVC toolset the
build discovers. vcpkg otherwise builds with the newest toolset of the installation it prefers. That toolset can lack a
compiler for a target (in the historical 14.51-default installation, the side-by-side 14.52 preview lacked an x64-hosted ARM64 compiler, so every fresh
ARM64 install failed), and for the compiled libraries linked into the product binaries (curl, 7-Zip, libjpeg-turbo) it is
newer than the toolset that links them, a known link hazard. `vcpkg-install.ps1` takes the installation as `build.ps1`
does (GitHub Actions: the workflow-selected MSBuild; otherwise the newest installation with MSBuild that vswhere reports)
and the toolset from its `VC\Auxiliary\Build\Microsoft.VCToolsVersion.default.txt`, before any lock, staging directory or
download; a missing or malformed file fails and names the file and the repair. For each selected triplet it writes
`.build\vcpkg-triplets\<platform>\<triplet>.cmake`: the selected vcpkg root's own triplet (`triplets\`, then
`triplets\community\`) copied unchanged in its own line endings, then `set(VCPKG_VISUAL_STUDIO_PATH ...)` and
`set(VCPKG_PLATFORM_TOOLSET_VERSION "<major.minor>")`, rewritten only when its bytes change. It passes
`--overlay-triplets=<that directory>` to `vcpkg install`. The pinned CI engine checks the default toolset and atomically publishes the overlay and its referenced local companions. RedSalamander owns installation selection, the original overlay header, the dependency lock, and the restore inputs that bind each published file. The ASan variants use the checked-in triplets and their shared chainload file. That file removes `/RTC1` and makes Debug executable, module and shared-library links nonincremental, including flags passed to non-MSBuild dependency ports such as OpenSSL. Other custom triplets follow the stock rules (leaf names only,
x64-/arm64- prefix mapping). A different triplet is a different package ABI hash, so the first install after this
change, and after a change of installation or default major.minor, rebuilds the packages; vcpkg's binary cache then
serves any root whose triplet text is identical. The functions live in `Tools/Modules/Build/VcpkgInstallSafety.psm1` and
keep the contract of DxUi's `Tools/VisualStudio.psm1` and `Tools/VcpkgTriplet.psm1`, a documented consumer interface of
the pinned library. The Ghostty ARM64 workflow installs before the DxUi checkout is restored. A parity test compares
both implementations whenever the pinned checkout is restored.

The pinned CI engine constructs the manifest install arguments. The product keeps vcpkg's default buildtrees,
packages and downloads locations and supplies the platform's staging root and compiler-pinned triplet overlay.
ARM64 also supplies the checked-in port overlay. The product preflight owns the explicit registry option and
retains the selected baseline and executable identity checks before passing that option to vcpkg.
Public build.ps1 consumes the selected platform's already prepared canonical tree. It checks
the required include, library and runtime directories and verifies both Git pins through
Initialize-RSVcpkgToolContext. When dependency preparation or compilation fails, `build.ps1` prints a copyable
`./restore.ps1` command for the selected platform and configuration alongside the original error.
The installer can reuse a matching restore record. A clean repair uses the pinned installer
with an explicit platform and `-Clean -RepairInterrupted`. The installer clears the shared
dependency contamination marker under the platform lock after successful installation.

Both direct and streaming MSBuild launches receive the runtime search path through
AdditionalEnvironment under their existing profile/platform lock order.
The receipt toolchain metadata query uses the same binding through canonical contained capture;
receipt arguments record the actual tool and registry pins and the pinned binding recipe.
The binding clears ambient compiler and linker flags and legacy forced vcpkg imports in
child processes. The parent environment remains unchanged. SDK admission inspects the caller's
raw overrides before binding. Existing SDK override refusals and dependency-header
classification remain required.

The governed installer retains its staging metadata and promotes only the triplet payload.
The installer owns the package status database and the zero-warning build gate still applies.
AWS SDK `1.11.880` is paired with the exact `aws-crt-cpp` `0.43.4` override,
matching the SDK tag's `crt/aws-crt-cpp` submodule. CRT `0.43.0` lacks the
ByteCursor Base64 overloads and encoded/decoded-length functions used by that
SDK, so a successful dependency restore alone cannot qualify the pair: clean
SDK compilation and the consumer Release build are required. The `aws-sdk-cpp`
floor equals that override, and the pair moves only together after that
re-audit. The vcpkg tool and registry baseline pins name one commit whose
version database contains every current manifest floor and override, including
the SQLite (`3.54.1`), libjpeg-turbo, curl, AWS SDK and CRT entries.
See [the SDK's CRT source](https://github.com/aws/aws-sdk-cpp/tree/1.11.880/crt/aws-crt-cpp)
and [the paired CRT declarations](https://github.com/awslabs/aws-crt-cpp/blob/v0.43.4/include/aws/crt/Types.h).

First-party native projects disable vcpkg MSBuild integration through VcpkgEnabled.
The scripted installer owns the restored tree. Build/VcpkgLinkDependencies.props
takes headers and explicit libraries from the matching platform and configuration,
with `ASan Debug` selecting the instrumented `<platform>-windows-asan` triplet. Run
`restore.ps1 -Platform <platform> -Configuration 'ASan Debug'` or select
`-Asan` when invoking the installer directly. Local and hosted builds use the same
triplet, and its CMake companion participates in restore identity and the CI cache key.
Normal Debug and Release keep the existing triplet and installed paths. Repairing an
interrupted platform install refreshes any existing or staged ASan triplet before it
clears the platform marker. RuntimeDependencies.props owns staged
direct, transitive and dynamically loaded port DLLs. RedLauncher has no third-party
link inputs and retains its static CRT. Historical receipts can still resolve their
recorded app-local tlog entries through the same path validation.

The Ghostty private-runtime builder has its own reviewed shared-resource scopes.
Its source, download, toolchain, cache, and product state beneath
`.build\TerminalEngine` is shared across configurations and platforms in one
repository, so a mutex derived only from the normalized repository root serializes
x64 and ARM64 runtime operations for that repository. Different worktrees derive
different mutexes. A validated cache hit MUST NOT take the session-wide canonical
drive lease. Only an actual rebuild takes the `R:` lease, and only while it maps
`R:`, applies the temporary overlay, runs the contained build, reverses the overlay,
and unmaps `R:`. An existing mapping is never removed automatically: the builder
reports the mapping and the exact manual inspection/removal commands. Every native
child is launched through the kill-on-close containment helper.

Locked Ghostty and Zig archive downloads retry curl's documented transient transport and HTTP failures,
including HTTP 504, up to three times with a two-second delay. Connection establishment has a 20-second
deadline and the retry-start window is 360 seconds. Source archives allow 120 seconds per transfer and a
540-second contained process. The pinned Zig toolchain archive allows 3,600 seconds per transfer to
accommodate sustained low bandwidth on hosted runners. Curl ends a Zig transfer when the rate stays below
1,024 bytes per second for 120 seconds. The 4,020-second contained process deadline covers the retry-start
window, one full Zig transfer and 60 seconds of margin. The 120-second post-exit output deadline also applies.
Permanent HTTP failures fail the build. Archive, content, executable and license hash checks and layout
checks are required after download. Offline runs use the verified cache. Partial files cannot qualify.
The retry applies to the dependency download. [curl retry contract](https://curl.se/docs/manpage.html#--retry)

Packaging has a separate repository-wide coordination scope because x64 and
ARM64 packaging can both publish beneath `.build/packages` or `.build/AppPackages`. The lock is acquired
only after compilation succeeds and is held through portable ZIP and Winget manifest
generation; ordinary builds and tests do not hold it. Standalone packaging entrypoints that mutate those locations MUST enter
the same scope, so invoking a child from `build.ps1` is a balanced same-thread
reentrant lease rather than an independent lock. Abandoned packaging ownership
fails closed until a reviewer restores shared packaging inputs/outputs and
explicitly removes the marker; a build-profile rebuild cannot silently clear it.

A standalone packager that reads `.build\<platform>\<configuration>` acquires
that artifact profile before packaging and releases packaging before the profile.
The portable ZIP packager uses the same artifact-profile then packaging lock order.
Package destinations stay beneath the canonical `.build/packages` or compatibility `.build/AppPackages` root.
A package failure or process interruption leaves an abandoned-operation diagnostic for
review; a build-profile rebuild cannot clear it. A repository lock does not authorize an
arbitrary external path.
Every existing component from the repository
root through a caller-selected destination MUST be non-reparse before and after
directory creation. Final package-file publication MUST use a unique validated
same-directory staged file, revalidate the complete guarded path immediately before
publication, and atomically move or replace the destination. A failed publication
must leave the prior complete destination intact. Native packager children use the
kill-on-close process helper. Portable packaging does not mutate machine-global
installer state.

The per-profile owner record MUST authenticate the owning PID instance with process
start time and executable path, as well as the exact lock path and random token.
Nested ownership is same-thread only, and distinct nested scopes release in strict
last-in/first-out order so process delegation markers cannot name the wrong lock.
A child may reuse ownership only through the
reviewed one-use delegation handshake, as an immediate child contained in the
owner's kill-on-close Job Object. Environment variables alone are not proof of lock
ownership. The admitted child may reenter that scope locally but MUST NOT delegate
the parent's authority to another process generation. Immediate-parent identity for
the current contained process is obtained through a local native process query; CIM is
only a fallback for other diagnostic process IDs and its availability is not required
for the delegation security boundary.

Before using a profile, residual `MSBuild.exe`, `cl.exe`, and `link.exe` checks MUST
require boundary-aware evidence for both this repository and the same output profile
(an exact output/intermediate path or matching MSBuild platform/configuration
properties). A process name by itself, a substring that only resembles the repository
path, or a process belonging to another worktree/profile MUST NOT block the operation.
Failure to enumerate process metadata is a blocking diagnostic, not permission to
guess or terminate.

Path evidence accepts exact quoted paths and reviewed attached compiler/linker
switches such as `/Fo<path>` and `/OUT:<path>`, while requiring token boundaries so
near-prefix or concatenated foreign paths do not match. MSBuild property evidence
parses separate switches and semicolon/comma combined property lists. The direct
`Invoke-SanitizedMsbuild.ps1` command rejects an invocation without explicit
Configuration and Platform properties rather than falling back to a broad scope.

When an absolute MSBuild `.vcxproj` path is lexically beneath another repository
root, generic Configuration/Platform evidence is attributed to a separate
worktree only when that project is inside a verified linked Git worktree of this
same repository, its `.git` admin directory has a valid backpointer and
common-directory record, and its root `Directory.Build.props` is byte-identical
to this checkout's canonical policy. That policy keeps MSBuild vcpkg integration
disabled for scripted restore (`VcpkgEnabled=false`, `VcpkgEnableManifest=false`).
The project, its ancestors through both repository roots, and both policy files
must be free of reparse points. That text
check does not prove evaluated output roots: inherited MSBuild properties,
project properties, or later imports can redirect a build. Therefore the
linked-worktree exception applies only to a strictly query-only invocation with
exactly one absolute `.vcxproj`, one `-getProperty:<identifier-list>`, explicit
`-noAutoResponse`, optional `-nologo`, and only the reviewed global properties
`Configuration`, `Platform`, `PreferredToolArchitecture`, and `RSBuildEnableTests`.
It rejects every target, build/clean/rebuild, restore, graph, logger, response-file,
and unknown switch. Actual MSBuild build processes remain blockers unless their
evaluated output and dependency roots are proven independent. Exact
output/intermediate paths and exact vcpkg install/include evidence continue to
take precedence and block even for a linked worktree.

`build.ps1` MUST never terminate an independently launched application merely to
replace its binary. If a process executable path exactly equals an output that the
selected build can replace, the build fails with PID, executable path, and available
command-line diagnostics and asks the operator to close it. Processes at other paths
are out of scope. Automatic termination is limited to descendants that the current
operation itself launched and contained in its kill-on-close Job Object.

Likewise, `Run-AllTests.ps1 -ExePath` is compatibility syntax only for the exact
normalized `RedSalamander.exe` beneath the selected repository, platform, and
configuration. A foreign or differently scoped path fails before artifact-lock
acquisition; the runner does not broaden coordination or terminate an unrelated
process to accommodate it.

An abandoned non-empty lock or stale authenticated owner record contaminates only
that platform/configuration scope. Tests and incremental/targeted builds for the scope
remain blocked until a successful full-solution `build.ps1 -Rebuild` for the same
platform and configuration clears the marker. A repair for one profile MUST NOT clear
or block another profile. Shared-dependency contamination is platform-scoped and
requires a successful full-solution rebuild for that platform; configuration does
not partition or independently clear the shared triplet marker.
Packaging contamination is repository-wide and is never cleared as a side effect
of an artifact-profile or dependency repair.


All first-party native project definitions expose Debug, Release and ASan Debug for x64 and ARM64,
including the manual Win32HelloCred and historical Gate-0 harness/probe projects. Additional build
lanes do not rewrite or requalify sealed historical terminal evidence. Reproducing that evidence
still uses its recorded source and toolchain identity. The current ASan Debug configuration forces
compiler instrumentation in every translation unit, `/MDd`, `/Od`, and compatible debug information.
STL container annotations are enabled in the application and the pinned DxUi ASan
archive. Restore writes a separate resolved DxUi props file and build identity for
ASan so ordinary Debug and Release, including qualified Release SDK use, keep their
current identities. A missing app-local sanitizer runtime fails the build. The existing PluginContractTests
`--asan-seed-heap-overflow` child remains the detection probe. Native ARM64 execution is required.

The seeded probe's two intentional volatile accesses retain the selected ARM64 volatile model.
Their C4746 annotation surrounds the isolated noinline probe definition; MSVC's ARM64 ASan
compiler does not honor a statement-only annotation for these accesses. It does not suppress diagnostics in ordinary tests
or replace the required expected-failure sanitizer detection check.
Toolchain receipts identify the MSBuild-selected compiler host and its matching SDK resource compiler,
rather than assuming Hostx64 on every machine.

DxUi is public: exact-pin HTTPS source restore requires no PAT or Actions secret. Anonymous Git and
public Actions API access were verified on 2026-09-09. CI can use its automatic read-only job token
for advisory API rate limits; unavailable/rate-limited advisory queries never change or reject the pin.

Hosted scheduling and scope selection follow [Build_UnifiedCI.md](Build_UnifiedCI.md).
Pull requests run compiler-free checks; admitted main native Release regression runs on
x64 and ARM64 before production. Explicit manual native and ASan qualification use
their configured profiles and architectures without advancing main qualification.
In-product tests require test-enabled receipt-bound artifacts; ASan retains its
seeded detector requirement. Cross-job/package handoffs still require portable attestation.
Runtime execution is rejected if host architecture differs from the selected target.
No custom DxUi secret is required; the public pin restores through HTTPS.

The reusable workflow restores the vcpkg and pinned Terminal runtime caches with
`actions/cache/restore` and saves them with explicit `actions/cache/save` steps placed
right after the dependency install and the solution build. The combined `actions/cache`
action saves only when the whole job succeeds, so a failing test step used to discard a
successful 25-minute dependency build on every red run.

The MSBuild executable must match the host: `MSBuild\Current\Bin\arm64\MSBuild.exe` on
ARM64 hosts and `Bin\amd64\MSBuild.exe` on x64 hosts, with `Bin\MSBuild.exe` (the 32-bit
x86 MSBuild) only as a last resort. `build.ps1` (every discovery strategy: vswhere, the
common installation roots, and `VSINSTALLDIR`), `Tools\Restore-DxUi.ps1`, the DxUi
consumer test, the CI "Select MSBuild" step, and portable ZIP packaging
all follow that order. The VC toolset
(`Microsoft.Cpp.ToolsetLocation.props`) derives the compiler host from the MSBuild
process's own `PROCESSOR_ARCHITECTURE`: it downgrades a requested `arm64` host to x86
whenever that process is not ARM64 and an `x64` host to x86 whenever it is neither x64
nor ARM64, so an x86 MSBuild on the hosted ARM64 runner could only drive the 32-bit
`HostX86\arm64` tools, whose heap could not optimize the largest Release self-test
translation units (C1002; the 32-bit linker restarted itself as 64-bit). With the ARM64
MSBuild, `Directory.Build.props` selects `PreferredToolArchitecture=arm64` for ARM64
targets (mirroring the x64-host rule) and the toolset keeps it. Toolchain receipts and the
DxUi consumer identity record the selected host.

Windows CI enables Git `core.longpaths` before checkout: retained test evidence includes repository paths beyond
the default Windows Git path limit. This setup runs on the disposable runner before any project validation.

Formatting: the root `.clang-format` is the one style. `format.ps1` formats, and `format.ps1 -Check` verifies without writing and lists every file that needs formatting. Both take clang-format from `Install-CiFormatter` in the pinned `.ci-engine`, which installs the build that the engine's `Policy/clang-format.json` pins (22.1.3 today) under `.build/shared-format` and verifies its SHA-256 and version; no Visual Studio, `PATH` or repository-pinned formatter is used. Both cover the files CI formats: `.c`, `.cc`, `.cpp`, `.cxx`, `.h`, `.hh`, `.hpp` and `.hxx` files under the `formatRoots` of `.ci/project.json` that its `formatExclude` does not match. Pull-request checks run the same formatter over the files the pull request changes, or over every file when `.clang-format` or `.clang-format-ignore` changes; drift fails the check and retains the patch. The manual `Commit PR formatting` workflow commits that formatting to an open same-repository pull request with an ordinary push and requests fresh checks for the new head.

`format-all.ps1` remains for one release as a deprecated wrapper of `format.ps1`: it runs `format.ps1`, runs `format.ps1 -Check` for `-WhatIf`, and refuses a `-RepositoryRoot` other than its own checkout.

The reusable CI build step checks the native build exit status immediately, before
any matrix validator or other native command can overwrite it. A compiler failure
must fail the build step and prevent native test/provenance acceptance; a missing
receipt is not the primary diagnosis for an already failed compilation.

## MSVC 14.52 Release compilation and linkage

All native profiles require the installed default MSVC **14.52.x** family with the v145 platform toolset. Discovery remains installation-independent. Restore rejects another default family before dependency compilation; MSBuild validates the selected family before compilation. Record exact patch/compiler/linker identities; GL archives and their final links require exactly matching tools.

Release explicitly uses /Gy and /GL, /OPT:REF and full /LTCG, with ordinary incremental linking disabled. Debug/ASan diagnostic optimization settings are unchanged. Preserve existing project-specific size/speed, warning, ISA, CRT and subsystem choices. Evaluated-profile tests check all six native configurations, pinned archives, and negative compiler/linker controls; resource-only satellites contain no C++ bodies.

Project references explicitly forward WholeProgramOptimization and VCToolsVersion into the adopted DxUi archive. Dependency identity includes releaseOptimizationPolicy=Gy-REF-GL-LTCG-full-v1 and is rehashed before choosing writable outputs. This separates the new archive policy without changing the adopted API/source pin. Keep header/library/compiler/CRT identities matched.

LTO is scoped to each final EXE/DLL and does not guarantee reduced size or improved speed. Retain baseline/candidate image hashes, sizes, build/link durations, fixture and dependency identities, every runtime/resource sample and concurrent-activity observations. Different compiler policies are an intentional experiment, not identical-profile evidence reuse. Cross-built ARM64 and headless functional passes cannot close native ARM64, interactive, or existing product/performance acceptance gates.

### CI toolchain preparation and audit evidence

The product-specific Windows workflows use the local `setup-msvc` compatibility action. It checks out the engine at the project pin and routes discovery, verification and hosted provisioning to the shared setup script. Shared setup reads `RequiredMsvcToolsVersion` and verifies the default compiler, linker, ASan target libraries, SDK and x64 LLVM PDB utility. Missing tools may be provisioned only on GitHub-hosted Windows runners using the Microsoft-signed Visual Studio Insiders bootstrapper.

RedSalamander supplies its canonical contained streaming-process function with a 45-minute installer budget. The function waits for the verified GUI bootstrapper's exit and retains stdout and stderr under `RUNNER_TEMP`. The shared setup accepts exit 0 or 3010, then verifies every required tool again. Failed hosted provisioning retains the installer logs. Local `-VerifyOnly` checks the installed toolchain through the same pinned setup. A successful hosted provisioning receipt establishes qualification.

[Full evaluated settings and differences](../../Measurements/Toolchain/2026-10-23-msvc1452/Settings.md) include both platform/configuration matrices and exact per-file metadata. [Microsoft installation guidance](https://learn.microsoft.com/en-us/cpp/overview/acquire-msvc) documents channel-specific acquisition. The published [runner image inventory](https://github.com/actions/runner-images/blob/main/images/windows/Windows2025-VS2026-Readme.md) does not establish that the required toolset is installed; runtime versions alone are also not compiler proof.


### MSVC 14.52 ARM64 AWS backend compatibility

ARM64 dependency installation selects Build/vcpkg-ports/aws-c-common, preserving the pinned registry's aws-c-common 1.0.3 source, upstream SHA512, CRT patch and notices. Update that overlay with the selected registry: the older 1.0.0 overlay lacks error helpers required by aws-c-io 1.1.0 and fails to link the October dependency graph. Local and hosted installs use the same compiler-pinned triplet and ARM64 port overlay; the CI dependency cache includes their helper and overlay bytes. A compiler/architecture-scoped CMake helper applies /Ob1 only to source/hash_table.c under the exact MSVC C compiler 19.52.37025.0, retaining /O2 elsewhere. The exact 14.52.37025 command crashes in lookup3.inl:640 with C1001; removing /MP, using /Zi, or /O1 does not repair it, while /Ob1 and /Ob0 compile. Canonical package/product builds remain required. This ARM64-only dependency change has no effect on the x64 size/performance experiment. Native ARM64/S3 performance remains unmeasured. The CMake regression checks affected and other compiler/architecture/file combinations; retained repros live under .build/msvc1452/compiler-repro-attempt2/3.

Workflow-selected MSBuild paths may use a custom or hosted temporary installation root. Discovery validates the executable's VS18-or-newer version, invariant MSBuild.exe binary identity and standard MSBuild/Current/Bin host layout; it must not require a Microsoft Visual Studio parent-directory name. Required MSVC14.52/compiler/SDK checks remain independent and mandatory.

The [native policy, console and dependency-path contract](Build_ConsoleAndPaths.md) owns /Wall without /WX, zero-warning acceptance, Debug/ASan symbols, Release-only ICF, common terminal results and verified short dependency folders.

The native build-policy configuration tracks the DxUi API revision recorded in `Dependencies/DxUi.lock.json` (`apiRevision: 6` under H5), aligning `Directory.Build.props` (`NativeBuildVcpkgTriplet`) and `Build/NativeBuildPolicy.targets` (`TargetName`-scoped private SDK include paths) while preserving `RSVcpkgTriplet`, `RSBuildCompilerDebugInformation`, zero-warning builds, and Release COMDAT folding safety across the six-profile matrix.

## Qualified pinned DxUi SDK inputs

The application retains its existing per-translation-unit Windows macro policy when importing SDK integration. Remove only the SDK sample defaults for `WIN32_LEAN_AND_MEAN` and `NOMINMAX`; imposing them globally changes Windows header availability and conflicts with existing source definitions. Keep Unicode, Release, CRT, compiler and every shared ABI/lease guard active. SDK admission does not suppress compiler diagnostics.

`build.ps1 -Configuration Release -DxUiSdkInputDescriptor <owned .build descriptor>` may reuse only the exact unchanged source/API lock through the shared qualified ABI contract. Missing compatible inputs and verified legacy v1 input availability retain Source. Invalid, corrupt or unsafe inputs refuse. Source metadata/header identity remains available to canonical validators; SDK mode skips producer dependency restore/compilation. The actual native MSBuild/profile and every translation unit retain the shared live-reader compiler/ABI guards before use. Mixed source/SDK properties refuse.

Build arguments bind the recipe, original input key/manifest and independent descriptor hash. `DxUi.sdk-input.json`, validated by `Build_DxUiSdkInput.schema.json`, is a captured artifact of the same sealed native receipt. It binds source/API/profile, original descriptor/archive/library/tool-reference identities and the actual selected MSBuild bytes. Module provenance binds each actual linker command and library/module bytes. Source builds revoke stale profile SDK records; changing recipes invalidates compatible build reuse.

The SDK reader remains open through all compilation/linking/provenance use. Closing reauthenticates the original held archive/payload and current source/tool inputs before a successful native receipt is published. Failure retains its primary diagnostics and releases ownership. A dependency cache supplies bytes, never a product test verdict.

Artifact use reopens the independently retained original SDK descriptor and rechecks the complete binding. MSBuild comes from the canonical selected registered VS instance's native host location, not a JSON-supplied executable. The reopened library/reference/input must equal the compiled record. A changed or unavailable proof refuses reuse and requires a governed build.

Artifact-mutating tooling must preserve the admitted dependency recipe when the runner re-attests the profile. Before suspending its receipt, capture the SDK build argument through `Get-RSBuildReceiptDependencyBuildArguments`, which independently reopens the original binding and closes its reader. Rebuild with that descriptor and compare the resulting recipe, input key, manifest and descriptor hash before publishing the new receipt to native readers. A missing/changed SDK or compatibility miss cannot silently turn an SDK runtime qualification into Source coverage.

SDK packaging is separate from build-time `-Zip`/winget generation: first seal the native build receipt, then use the canonical installer packaging command. Verify every profile output against that receipt and current source, reopen SDK input once, validate every shipped module's matching dependency recipe, copy the complete SDK `licenses` closure and close the reader after use. Unknown, mixed, missing or stale recipes refuse. Native package extraction/smoke and test-disabled production remain required. The existing Source portable-attestation exporter/importer refuse SDK-backed arguments until an independent portable SDK descriptor contract is implemented.

## Runtime inputs of selected test projects

Native test projects must declare every first-party executable, plugin and satellite
they load or inspect as a build dependency, including runtime-only inputs with
`LinkLibraryDependencies=false`. `ViewerPETests` includes the six viewer plugins
and its Common/application PE fixtures; `PluginContractTests` includes its plugin
and Terminal satellite producers. A selected build may consequently build the
application when it is a real test input. Existing warm output is never evidence
that an undeclared dependency is available on a clean profile. Runtime staging
continues through `RuntimeDependencies.props` and the shared MSBuild targets.

### Captured local Visual Studio metadata

The VSwhere probes in Tools/Restore-DxUi.ps1, build.ps1 Find-MSBuild and
Get-RSVcpkgVisualStudioInstallation are metadata, including when their parent is
noninteractive. They use Invoke-RSCapturedProcess over the canonical contained
Invoke-RSStreamingProcess boundary: literal arguments, explicit current filesystem
working directory, separate silent stdout/stderr and actual exit, with no artifact
write delegation. Public restore and vcpkg discovery refuse a nonzero query exit;
root build discovery retains its documented next-strategy fallback. Preserve
workflow-selected fast paths, query selection and native-host preference.
This metadata policy does not change real interactive MSBuild or installer
console inheritance. The shared projection cannot establish that an executable
is read-only; its callers own that bounded policy. A repaired launch path is not
proof of the creator or cause of a historical foreground surface.

### Qualified API4 process-capture Source consumption (historical predecessor)

Prior to H5, `Dependencies/DxUi.lock.json` selected API revision 4 at qualified DxUi
[`7fb2ab71852087d93b3a3e5b3ba504c37f56267c`](https://github.com/RedSalamanders/DxUi/tree/7fb2ab71852087d93b3a3e5b3ba504c37f56267c).
Exact-source [producer validation](https://github.com/RedSalamanders/DxUi/actions/runs/43769081609)
and [formatting](https://github.com/RedSalamanders/DxUi/actions/runs/43769081636)
passed. Its complete normal paired P/T8 study retained all 144 reports and passed
the trusted-policy gate with all 24 exact-budget slots held. These producer results
established the source-adoption prerequisite; they did not qualify this consumer's ABI,
headers/archive combination, build outputs, platform behavior or desktop/Full suites.

### Qualified API6 Source consumption

Under plan H5, `Dependencies/DxUi.lock.json` selects API revision 6 at qualified DxUi
[`912cb21f4ba8a0ad9cae3a5cf8f66d3c210ac58e`](https://github.com/RedSalamanders/DxUi/tree/912cb21f4ba8a0ad9cae3a5cf8f66d3c210ac58e)
(`targets: ["DxUi"]`), backed by DxUi [producer validation](https://github.com/RedSalamanders/DxUi/actions/runs/47264214273).
`.ci/project.json` pins `.ci-engine` to `d8ace2938e23e4a325b235bb0e567d34b255af68`, and
`Directory.Build.props` / `Build/NativeBuildPolicy.targets` align `NativeBuildVcpkgTriplet` and
`TargetName`-scoped private SDK include paths with DxUi `912cb21f4` while retaining
`RSVcpkgTriplet` and `RSBuildCompilerDebugInformation`. Consumer adoption restores matching
headers and builds the archive with this repository's compiler, CRT, and six-profile flags;
producer qualification does not replace consumer CI, native ARM64 runtime execution, or
authorized `RequiresInteractiveDesktop` acceptance, archived in `Specs/Plans/Done/DxUiApi6Adoption_2026-11-25.md` after PR `#512` (`bc0fe4b0a`).

### Background Git metadata and provisioning launch closure

Run-AllTests' three tracked build-graph reads, hosted stock-preparation HEAD and
vcpkg-tool HEAD/probe queries use the canonical contained, sanitized no-window
capture boundary, with literal arguments, concurrent separate streams and actual
exit checks. Failed graph discovery refuses governance admission rather than
silently supplying an empty graph. Stock preparation gains no additional desktop
or foreign-window authority from its HEAD query.

Scoped planning, tool/spec inventories and snapshot/archive provenance also remain
usable for their existing bootstrap queries without a restored CI engine. Their
finite private transport exceptions are cataloged in Core_SharedHelpers and guarded
before launch: no shell/window, both pipes drained, exact exit and owned process
cleanup. Raw JSON/NUL/binary readers are not converted to line projections; ordered
stdin batches retain their existing encoding, newline and EOF contract. These
exceptions preserve inherited environments and introduce no public process API.

The vcpkg provisioning wrapper can clone, fetch and checkout under its existing
provisioning/dependency locks. It uses delegated streaming, retaining inherited
artifact-write authority and its existing merged diagnostic projection; never
route those writes through the read-only/no-delegation projection. The optional
cat-file existence query uses actual captured exit to preserve fetch/recheck behavior.
Real MSBuild/installer interactive console inheritance is unchanged. Full cache and
receipt closures already include the changed safety/identity/streaming dependencies;
source identity invalidates reuse without a new key, cache purge or engine change.
No launch-policy correction establishes a historical Terminal creator or a speedup.

Known Git text stdout is UTF-8 independently of the caller's console code page.
The specialized engine-independent transports select that stdout decoder explicitly.
Canonical Invoke-RSCapturedProcess/Invoke-RSStreamingProcess expose one optional
per-child StandardOutputEncoding override, selected by known Git callers (including
the DxUi Git projection and delegated vcpkg provisioning). The default remains
unchanged for MSBuild, VSwhere, installers and arbitrary metadata; stderr decoding,
ordered stdin encoding, inherited environment and raw binary readers are unchanged.
Production code never changes global Console.OutputEncoding to decode a child.
Actual Unicode Git path controls run under CP437 and UTF-8 and restore the caller;
an earlier controlled UTF-8-only pass did not establish the CP437 path contract.

Fingerprint/archive line-and-stdin queries share the one internal, import-free
Testing/GitMetadataCapture.psm1 transport. Domain wrappers forward @PSBoundParameters
unchanged, preserving omitted versus empty stdin; other distinct policies stay local.
Scheduled compiler-free Git fixture calls use the named TestSupport fixture helper
in the prepared harness, preserving arguments, CWD, native exits and stream redirects.
No temporary/global Git shim substitutes for a production fix. Existing tests do not
rely on $? or cross-stream ordering/error object types; no stdin-pipeline scope is added.
### Git metadata prefixes and explicit fixture payloads

The shared engine-free Git transport's optional `PrefixArguments` retains command-local
global options before `-C <root>`; its default is empty. The Ghostty candidate metadata
adapter uses this only to preserve its existing `-c core.longpaths=true` order. Status
HEAD lookup and candidate inventory remain read-only; no Ghostty runtime pin, build,
package or publication behavior changes.

The real vcpkg bootstrap batch remains an inherited interactive installer payload.
`Invoke-RSVcpkgBootstrapPayload` is a private invocation seam with the original routing
and actual returned exit; the initializer retains its managed-path locks, executable
marker check and nonzero failure. Test fixtures replace only that launcher with an
explicit owned no-window `cmd.exe` boundary that executes the real batch and preserves
its arguments, marker and exit, including failure 19.
