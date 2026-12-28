# Repository tooling

Build and SDK reopen share host-ordered MSBuild discovery through
`Modules/Build/MSBuildInvocation.psm1`. Explicit Clean failure stops the build;
combined Clean/Rebuild performs the Rebuild clean once. DxUi restore preserves the
current PowerShell host and complete nested policy identity.
In GitHub Actions, build and SDK reopen share explicit workflow selection validation
and the PATH-only fallback. Dependency installation uses that same PATH-selected
installation; a newer registered installation cannot silently replace it.
Public `build.ps1` validates already prepared platform dependencies and the managed
vcpkg pins, then binds the restored runtime path to both MSBuild launch paths and
receipt metadata queries. A failed build prints the matching `restore.ps1` command.
MSBuild takes its include and link inputs from the repository properties. SDK admission
checks raw overrides before child binding clears ambient compiler and linker flags.
Parent environment and existing lock order remain unchanged.

Use `build.ps1 -Analyze` for MSVC analysis of the selected source profiles.
Each run keeps its binaries and intermediates in a fresh `.build/analysis`
directory. See the [diagnostic analysis contract](../Specs/Build/Build_Toolchain.md#diagnostic-code-analysis)
for prerequisites and receipt boundaries.

Residual-build checks exempt a linked RedSalamander worktree only for a strict,
side-effect-free MSBuild property query with matching root policy. The check requires
MSBuild vcpkg integration disabled for scripted restore (`VcpkgEnabled=false`,
`VcpkgEnableManifest=false`) alongside the exact output and installed-triplet roots;
matching props text does not establish evaluated build output ownership.

Filtered Ghostty Commands qualification verifies archived native case bytes and
selection, current source/artifact receipt, both aggregate summaries and invocation
identity before accepting directed exit 2. Repository coverage remains NOT_EVALUATED.
The shared scope manifest selects exact unattended entry IDs. The canonical runner owns their execution and evidence. The selected-suite adapter projects the completed archive into the shared report format under `.build/reports`.

Native startup diagnostics print the start and elapsed time of File Operations
profile/volume setup, the existing interactive lease wait, and contained process
launch. Keep the parent console log when investigating a delay. The rows do not
change native deadlines or qualify performance/coverage.

`Run-AllTests.ps1` also logs direct owned launch facts for original execution,
case inventory and failure classification: a per-launch join ID, actual no-window,
hidden and redirection flags, requested desktop, captured PID/job query result,
native exit, redirected-stream drain and containment-close return. Process creation
identity is explicitly unavailable when the existing launch object does not expose
it. Hosted boundaries log action and retirement phases separately. These rows do
not observe other process creation; absent rows and a completed close do not prove
background absence, descendant quiescence or the creator of a foreign Terminal.
Nonfatal diagnostic failures preserve native/action/retirement results. Cleanup
still runs if a fatal before-close or before-retirement diagnostic propagates;
successful-close rows require the close call to return.
Identity fields use the explicit property accessor: PowerShell's adapted dot and
`.Value` reads can hide getter exceptions. Ordinary accessor failures retain an
unavailable result and the underlying error code; fatal underlying causes propagate.
Aggregate branches are preserved when classifying fatal causes. Earlier execution
or cleanup errors remain alongside fatal diagnostics, both owned disposal attempts
still run, and fatal setup diagnostics retain their original setup ErrorRecord.

`Build-LocalSdkCandidate.ps1` explicitly builds the Release application and plugin
closure against one independently hashed local DxUi descriptor. Supply the native
Visual Studio `-MSBuildPath` selected for the application and a positive `-BuildNumber`
to avoid the ordinary version-state allocator. Prepare ordinary platform
dependencies and terminal inputs first. `RSOutputRoot` isolates application, plugin,
language-resource and intermediate outputs; `RSBuildRoot` retains dependency inputs.
The existing platform dependency lock excludes mutation during the build, and an
abandoned or contaminated dependency state is refused without repair. Every native
project verifies the shared output lease; actual DxUi consumers retain the full ABI
guard. Manifest installation and terminal dependency builds are disabled for this recipe. The local
build/link record grants no test, package, repository or production acceptance.

Build several native projects once with `build.ps1 -ProjectNames ViewerText,ProductUiTests`.
This evaluates their solution and deployed runtime union and publishes a selected
receipt. Selftest-only All/Compare/Commands/FileOps accept their exact application
union with byte verification; PR/CI/Full and package gates retain full-solution
receipts. Selection cannot grant contamination repair rights for the full solution.
After agreeing to a desktop window, use the exact viewer entry selector to run only the four
standalone interactive viewer entries from a verified build.

```powershell
$viewerEntries = 'viewer-pe.interactive','viewer-sqlite.interactive','viewer-pe.find-prompt','viewer-pe.goto-prompt'
./Tools/Run-AllTests.ps1 -Suite CI -ValidationMode Fresh -Configuration Release -Platform x64 `
    -SkipBuild -ViewerDesktopEntryId $viewerEntries
```

Add `-ExplainPlan` to list the exact selection without running it. Each selected executable retains
its canonical desktop lease and command arguments. The resulting evidence is filtered.

All runner build modes enable the native test surface. Before desktop admission or
launch, in-product cases require both a test-enabled receipt and the actual PE's
ENABLE_TESTS resource marker; production artifacts fail closed, including SkipBuild.
Runtime-loaded test fixtures are declared by native project references. Viewer
PE tests require the application/Common PE inputs, so their honest selected
closure includes those producers; plugin contract tests include their full roster.

Affected validation now plans before compiling. Reviewed native entry producers
select their solution/runtime union; unknown/shared inputs, artifact writers and
missing producer bindings retain the full build. Inputs must remain unchanged
through build selection. Prose/empty changes with no affected entries execute no
native build or tests, acquire no profile artifact lease, and skip historical-run
scavenging. Changed prose still runs changelog, tooling and specification ownership
checks. Diagnostic plans and completed archival grant no Full pass or Resume seal;
the canonical result remains NOT_EVALUATED (exit 2).

Local workspace snapshots, build receipts and validation fingerprints bind the actual
ignored `.ci-engine` through the shared source-input reader. Restore the exact clean
pin before using those tools. Missing, modified, foreign or mismatched engines refuse
reuse; generated engine output does not alter source identity. Existing local and main
gates remain required.

Explicit exact Full Resume preserves individually verified promoted entries from a
closed failed/interrupted campaign. Failed entries and incompatible inputs execute;
running/invalidated origins grant no reuse and corruption remains fatal. Original
failures stay recorded. This is local continuation under the existing gates, with
complete artifact/epoch/input checks; it grants no hosted delegation or main adoption.

Automatic runner startup records unsafe-link archival refusals in the existing
per-run `evidence/run-archive-records/<run-id>/retained.json`. Later startup leaves
that original tree untouched after fresh path/owner checks, and reports repeated
refusals as a count. This record grants no test pass, cleanup or archive completion.
After investigating/repairing a retained run, an explicit
`Save-RSTestSandboxRunEvidence -TestRoot <marked-root> -RunId <id> -Abandoned -Disposition interrupted`
through the TestSandbox module always rechecks the current complete tree. Other
transient archive failures continue to retry; current-run closeout never skips verification.

The sanitized child-process factory uses the pinned shared policy to assign a
private compiler metadata-service endpoint to each child without changing its
parent. Restore `.ci-engine` at `.ci/project.json`'s exact commit before local
process/build tooling. Both direct and streaming routes keep their existing
contained ownership and environment transport.
Background dependency and sanitized SDK/MSBuild invocations use the canonical
captured streaming route with no console window and the same operation delegation,
locks, arguments and exit status. Interactive builds retain their existing route.
See `Specs/Build/Build_Toolchain.md` for the caller policy and complete identity/cache closure.
Missing policy/API preparation now reports the recovery instructions in
`Specs/Build/Build_Toolchain.md`. After restoration in the same PowerShell session,
the factory refreshes changed cached policy definitions and retains unchanged
imports; read-only environment helpers do not prepare that dependency.

Validation rejections retain a `validation_acceptance` failure with the rejected
contract's reason codes. Unallowed skips name the missing cases; successful
assertions and earlier failure details remain visible in the same result.

Locked Ghostty and Zig archive downloads retry transient HTTP and transport failures within fixed time
limits. The pinned Zig toolchain has a longer transfer deadline and a minimum transfer rate to handle
slow hosted runners. Permanent failures, wrong hashes and invalid archive layouts fail the build.
Offline builds use the verified cache. See `Build-GhosttyTerminalRuntime.ps1` help and
`Specs/Build/Build_Toolchain.md` for the bounds.

The manual native suite defaults to Full. Its explicit CommandsHandoff, FileOpsVolumes and
ViewerSpaceCapture choices run one fixed hosted diagnostic case each; the adapter accepts filtered exit 2 only
after checking exact archived native results, quarantine state and source-bound receipt.
These choices leave repository coverage NOT_EVALUATED and publish no regression receipt.

The existing manual workflow also accepts platform All (default), x64 or ARM64.
`CommandsUiAttribution` runs the existing help/observer-control case first and three
fixed Preferences, path-detail and menu-hover cases once each, using one test-enabled
build and independent canonical Commands/Fresh/SkipBuild processes. The module owns
their marked-sandbox context, independent streams/coverage, unique child IDs and
archive-relative index. Changed source/receipt bytes, retries/repair, missing proof or
unsafe retirement stop later launches; an ordinary fully proven case failure remains
failed, and any failed/unexecuted row fails the job. This is filtered attribution,
not Full or production qualification; see `Specs/Build/Build_UnifiedCI.md` for the exact list.
Each child passes `-RequireCleanQuarantine`; the canonical reader refuses blocking or
invalid ledgers before native work and the runner cannot dispatch a repair under this
opt-in. Preflight and post-run checks do not replace that guard. Ordinary callers keep
the existing default repair behavior.

Hosted native interactive entries use the rendered `WinSta0\Default` desktop on this project's
GitHub-hosted runner. Paired comparisons retain the original fixture on both sources.
A thread-owned neutral window must prove real foreground and focus before child launch,
keep its queue live, and restore the original foreground and native focus after contained
child drain. Its thread joins before the retained desktop handle closes. The canonical
boundary clears its no-activation style only after verified acquisition, preserving all
other style bits; restoration services at most one queued message per bounded wait.
After an accepted return request it tolerates a transient null foreground within the existing deadline,
while still rejecting another window and requiring the original foreground and focus.
Each interactive entry holds its existing mutex, explicitly directs contained children to Default,
and uses the existing native warning and assertions. No input desktop is created or switched.
Boundary setup and restoration errors remain failures. Setup logs retain a bounded captured
ErrorRecord/exception traversal and emitted text, including visited nonaggregate messages,
omitted aggregate-summary markers, existing HResult/Win32 codes and truncation markers,
without fresh observations or replacing the original error after nonfatal diagnostic failure.
The underlying failed focus query separately saves its original error before a single read-only
window/thread/process/foreground sample. Its context records the actual arguments, input structure
size and call stage; the sample is non-atomic and failed GUI output fields remain unspecified.
Fresh facts precede the older identity under the same field cap; observer capture is created
only in the failure helper, without adding its closure to a successful query.
It grants no retry, focus or qualification authority. A private normalized inline-source identity
rejects stale Add-Type reuse and requires a fresh PowerShell process on mismatch.
Retirement logs retain the complete exception chain; existing fatal diagnostic propagation stays binding. A filtered diagnostic remains
NOT_EVALUATED; complete native qualification still requires its full selected plan.

The project adapter selects approved stock-surface preparation only for its hosted native ARM64
ReleaseTest and interactive Qualification entries. Inside the existing interactive mutex, it may
request one ordinary close each for the exact stock Microsoft account, Search and WSL update
startup foreground surfaces after identity and session revalidation. WSL also requires its
held process creation to match query-only CIM and exact parsed update arguments. After the
contained action returns 0 or 1 and its process-desktop scope retires, the same entry may request
one close for a different verified WSL updater in the foreground while the boundary is live.
The original native exit status is preserved.
At startup, a hidden WSL console stays observation-only within the current deadline. A hidden
console still in the foreground at the deadline fails setup.
The original foreground and focus still have to pass retirement. The fixture retains create-only
intent and result records beneath the marked test root, with a separate pair for retirement.
It observes the delayed Search transition for five seconds after account
retirement. The exact same-session GitHub compute-agent console may be observed without a close
request; it remains subject to the owned boundary's foreground, focus and restoration checks.
Unknown surfaces fail closed; local, x64, self-hosted, other-repository and paired
studies do not perform these actions. Native focus, input and capture assertions are unchanged.
Stock audit completion retains first/last foreground-instance snapshots and observation counts.
Minimal creation identity comes from the original held query lease. Unknown refusal adds
failure-only canonical process facts on that exact captured tuple and borrowed lease, with
creation matching and a final relation recheck; it never reopens the captured PID.
Unavailable facts, parent compatibility and any-job membership grant no ownership or close
authority. Foreground snapshots cannot prove background absence or creator identity.
Console diagnostics omit raw image paths, titles and command lines. Private stock audit records
keep their existing fields. Observation errors cannot replace the primary refusal.

When direct foreground acquisition is refused, the selected hosted native x64 role or the opted-in native ARM64 role may use one
registered Alt+F24 handoff to the owned neutral fixture window within 500 ms. The inline
.NET host checks held input and current desktop/foreground/focus, accounts for partial
key insertion and release, and retires its callback before owner-thread drain. This runner
prelude precedes the child warning; product keyboard input keeps the canonical native
warning and lead time. Actual foreground, native focus and restoration remain required.

The explicit DesktopProbe choice reads window-station, calling/input/foreground desktop
names and query errors on the existing hosted runners before dependency installation or
builds. It retains source-bound `desktop.json` evidence without input, activation or display
changes. Missing names remain unknown, and its result is NOT_EVALUATED for native coverage.
The same evidence contains exactly one explicit-thread/foreground-zero GUI comparison inside four
foreground identity samples, one bounded window-class read and actual process/OS architecture.
Null or changed identities prohibit interpretation. Errors and successful-query outputs are retained
separately; no unavailable focus, console class or error code grants activation, retries or acceptance.
This non-atomic observation changes no `ReadFocus` or restoration behavior. Toolchain/cache setup may
precede the adapter's early return even though dependency installation and product builds do not.

The separate hosted foreground fixture samples the original focus through the documented foreground
queue (`GetGUIThreadInfo(0)`) with strict before/after original identity and returned active/focus-root
checks. A successful null focus is distinct from unavailable GUI state. Saved focus identity never
rebases. Related cross-owner focus is observable but cannot grant write admission: the fixture refuses
before acquiring foreground when that saved state cannot satisfy the conservative restoration predicate.
Owned-window `GetFocus` readiness, the one original-HWND restoration request and existing waits remain;
no original-focus query runs while the owned/null handoff is settling. No console compatibility or
historical-error repair is established without the separate actual runtime witness.

The explicit Release R0ePaired choice requires an immutable `baseline_ref` and runs
`Invoke-R0ePairedValidation.ps1` on each matching native architecture. It retains an isolated
baseline build and five fresh canonical processes per side with the same hosted build number,
dependencies and profile. The two-second ceiling, exact workload/counts and matched p95
bound remain enforced. Partial logs and failed native results remain available. A timing-only
RED baseline ends with a failed diagnostic job and NOT_EVALUATED coverage; it never becomes
a passing native, Full or release receipt. No diagnostic choice publishes production artifacts.

The validation Git fixture uses repository-local LF handling so hosted global Git settings leave
fixture contents and diagnostics deterministic.

Source-scanner reparse fixtures retire their exact owned links in finally blocks and
verify target bytes before completed-run archival. The archive refuses retained absolute
links; passing scanner assertions do not waive that final archive gate.

The Full tooling deployment fixture bounds its contained targeted compiler operation to
60 minutes; product performance budgets remain independent. See the
[rebuild and receipt contract](../Specs/Build/Build_Toolchain.md).

Artifact-writing fixtures receive the verified receipt's build number through the
runner-owned `RS_VALIDATION_BUILD_NUMBER` process value. Their targeted rebuild and
subsequent full-profile re-attestation retain that same number.

The root build captures native artifact and DxUi provenance after native compilation, then
verifies captured bytes and uniform test-surface metadata before receipt publication. ZIP
staging must preserve that native closure; see [build evidence authority](../Specs/Build/Build_Toolchain.md#build-evidence-authority-operation-startrail-implemented).

`New-RSTestSandboxLink` resolves a relative link path against PowerShell's location once and uses
the resulting absolute path for both sandbox checks and creation, even when the process directory differs.

Hosted CI/Full and nightly shuffle UI runs wrap native validation in
`Invoke-RSWithHostedTestDesktop` from `Modules/Testing/HostedTestDesktop.psm1`.
It selects a supported sufficient display mode, reports work-area/session/foreground facts,
and restores the original mode on failure or success. Its verified neutral window becomes
eligible for automatic return after modal teardown and may appear on the hosted taskbar.
It refuses local invocation; native focus warnings and leases remain required. See the [self-test contract](../Specs/Testing/Testing_SelfTests.md).

The nightly shuffle consumer restores the exact pinned DxUi source before importing its portable
attestation; receipt use still verifies that source identity and every attested output byte.
Protected native actions check child exit status at the call site and throw on failure. A workflow
reports success only after that check and display restoration complete.

RedMonitor shares one vendored client header/license. Verify-RedMonitorClient.ps1 checks local hashes
without Git/network/viewer work. Update-RedMonitorClient.ps1 -Commit FULL_SHA is the explicit dependency
update operation. Restore-RedMonitor.ps1 is a compatibility alias for local verification only.


The I42 Copy/Move selection-convergence completed record has exact-path admission in the specification
inventory; a date-shifted sibling remains rejected. Admission does not complete the WIP plan or qualify
its implementation. The reviewed storage cases below retain their separate no-activation contract.

The five 2026-10-19 File Operations UI/screenshot records and the
[five-stash review](../Specs/Plans/Done/StashReview_2026-10-19.md) also have individual
exact-path admission. Focused tests reject all six date-shifted siblings and an
unreviewed companion; admission does not establish runtime qualification.

The completed October 20 waiting-card record also has exact-file admission.
Its focused guard rejects a date-shifted sibling and an unreviewed companion.

The I49 agent/skill remediation record has exact-file admission under `Specs/Plans/Done/`.
Its guard rejects a date-shifted sibling and an unreviewed companion. This records guidance and
package-check closeout; native runtime qualification remains outside that review's scope.

The I54 dependency integration record has exact-file admission. Its guard rejects a date-shifted
sibling and an unreviewed companion; it grants no broader runtime or performance qualification.

The I55 unified CI implementation record has exact-file admission after the owner's closeout split.
Its guard rejects a date-shifted sibling, an unreviewed companion and premature I56 hosted-acceptance
closeout. Hosted qualification remains explicit in I56; admission is not a product or release pass.

The [I69 delivery record](../Specs/Plans/Done/FileOperations_DecisionsAndResults_2026-12-14.md) has exact-file admission.
The focused guard rejects a date-shifted sibling and an unreviewed archive of
[I71](../Specs/Plans/WIP/FileOperations_ResidualsAndQualification_2026-12-25.md), which owns the remaining File Operations work and qualification.

Current CI contract tests follow the shared compiler-free PR and paired Release regression pipeline, manual
extended/shuffle diagnostics and canonical vcpkg source initializer. The two sealed Terminal workflows retain
exact Dependabot exclusions; shared-engine updates coordinate the manifest and callers. Winget guards inspect
the current installer/receipt module and its entrypoint, including owned cleanup, rather than obsolete inline code.

`Restore-DxUi.ps1 -Platform x64 -Configuration Debug -CheckUpdates` restores the exact
`Dependencies/DxUi.lock.json` pin before an IDE build. Root `build.ps1` performs this automatically.
The source and compiler/SDK/CRT-isolated outputs stay under `.build/dependencies/DxUi`; a dirty
managed source rejects build/test reuse. The optional newer-version notice never edits the lock; a validated candidate
is yellow and prints the normal update command plus its `-UpdateOnly` alternative. A candidate without a successful
completed DxUi validation is red and must remain pinned.
New managed clones enable Git long paths for metadata creation and persist them locally before checkout.
Both architectures share a source mutex. The tool stages and verifies each fresh DxUi and vcpkg checkout
before publication, so a failed attempt can be retried.
The vcpkg safety data checks need the normal DxUi restore and locally available Git objects for the exact
`vcpkg.json` `builtin-baseline`, using Git with `--no-lazy-fetch` support. Only executing data cases materialize the
required version database and ARM64 AWS port files into an owned TestSandbox fixture. They verify each materialized blob
and do not qualify the current executable checkout or bootstrap. Missing commit/tree/blob objects remain prerequisite
skips subject to the runner's terminal skip policy; raw blob materialization or content mismatches fail.
The mirror check uses the shared short source locator and verifies the full Git HEAD before importing modules.
Missing prerequisites remain incomplete Full coverage; they are not new environment-skip exceptions.
The compiler/linker policy audit queries ordinary profiles with an explicit child debug-format
property, so Full's ambient Embedded recovery mode cannot change the expected Debug `/ZI` policy.
It preserves the caller's environment and retains the broken compiler/linker controls.
The pinned-project binding also classifies CI's injected application vcpkg include directory
as external, retaining MSVC/SDK defaults. `CiDependencyWarnings.Tests.ps1` compiles contained
before/after and first-party negative controls; it launches no application or desktop input.
Post-build CI uses `Get-RSDxUiSourceIdentity` to locate and verify the short SDK checkout
before executing its native matrix validator. The workflow must not construct a full-hash source path.
`Update-DxUi.ps1` makes that branch update: it accepts only a current `main` commit with successful completed DxUi
CI, changes the lock, and runs the Full suite. `Update-DxUi.ps1 -UpdateOnly` skips the local suite only when matching
product validation already passed in another environment; neither form creates a commit.
Restore evaluates the selected configuration's first-party compiler host and preserves explicit
`PreferredToolArchitecture` overrides. The library project reference forwards that same host.
See `Specs/Build/Build_Toolchain.md` for the manual upgrade and per-module provenance contract.


`Tools/` contains the repository's supported developer commands, build and test
helpers, release policy, and preserved terminal-engine evaluation evidence. Start
here instead of guessing from a filename.

Portable ZIP tests verify the expected release matrix, PE architecture, checksum
integrity, and absence of the ENABLE_TESTS marker or reserved test exports. The
shared PE test-surface policy also checks native artifacts before release receipt
publication.

The exact FileOps-only `FileOps_IdentityInterlockWaiting`, `FileOps_ReviewRemediationContracts`, `FileOps_CrossRootLocalCopy`,
`FileOps_SmallFileCopyCost`, `FileOps_SelectionShapeLocal`, `FileOps_SelectionShapeSmb` and
`FileOps_SmbExactRenameProvider` and `FileOps_SmbCorroboratedRenameProvider` storage and route regressions
run without activation or a desktop
lease, alongside `FileOps_RepeatDecisionContracts`, `FileOps_ChangeAttributesOutcomes`, `FileOps_AlertOverlayUxAccessibility` and the reviewed folder-progress
witnesses. The exact `Phase7_DeleteItemsNestedRootsWake` case uses only owned files and a joined Local Delete
worker, so it also runs without a desktop lease. The exact `FileOps_DeferredExitRefusesNewWork` case verifies the deferred-close ingress
gates using owned windows. The exact `FileOps_ClearCompletedScope` case uses a private popup.
The exact `FileOps_CrossVolumeMoveAclCleanup` and `FileOps_CrossVolumeMoveMetadataDenied` cases use the F6 command on owned windows and an NTFS source.
Select a marked second volume with `-AllowAlternateVolumeTestRoot`.
The exact `C0_CurlCommittedMutationResponseLost` case uses a loopback FTP fixture and no desktop lease.
The exact `FileOps_ProviderCapabilityMatrix` case uses owned providers and task controls.
The exact `FileOps_CollectedCollisions` case uses owned Local files and direct Bridge Copy decisions without a desktop lease.
The exact `FileOps_RepeatedNonClipboardCopyStorage` and `FileOps_RepeatedNonClipboardMoveStorage` cases use owned tasks and sandbox files without a desktop lease.
The exact `FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof` case uses an owned provider, synthetic task decisions and sandbox data.
The exact `R0fGraph_FakeGraphReadWriteCreateRenameRecycle` case uses the owned Graph loopback fixture and the local sandbox.
The exact `Phase16_RemoteOneDrivePersonalInlineRename` case uses saved sign-in and a fresh child of a configured OneDrive test folder.
Broad filters, other suites and proof injections retain normal desktop requirements.
`FileOps_IdentityInterlockWaiting` also exercises the shared transfer budget with private sandbox
files and simulated unsupported destination IDs, plus capacity/exclusive waiting-card captures.
The source-contract guard retains the host bridge route for these qualified new-file jobs.

PR delegation uses `Get-ScopedPrWorkflowDigest` over reusable workflows, local action
contents, tooling, scripts and build/test policy inputs. Changing a delegated test runner
invalidates coverage even when `ci.yml` is unchanged. Recompute the reviewed manifest digest
after execution-policy changes; missing or unresolved local dependencies retain local work.

`test.ps1 -Full -Interactive -AllowAlternateVolumeTestRoot` passes the explicit cross-volume opt-in to
the canonical runner, including focused FileOps runs. The default stays disabled. The primary sandbox's enabled
`path.local.alternate` resource restricts selection to its exact marked root; new drive-root initialization still
requires separate authorization.
Discovery never creates or marks a missing physical alternate root. Initialize the
exact path separately with authorization before opting in to its use.

The standalone scheduler accepts empty cheap-work selections, including the real deferred
Full remainder consisting of interactive viewer entries. It retains every later entry in
its original order and does not turn deferred coverage into Full acceptance.

Case inventory uses the native early-exit `--selftest-list-cases` protocol without
acquiring the desktop lease. It performs no UI startup or case execution; actual native
test processes retain their entry's warning, desktop admission and restoration.

The machine-readable source of truth is [`tool-inventory.json`](tool-inventory.json).
Ghostty lock rejection retains field-specific schema diagnostics when PowerShell's `Test-Json`
returns false without nested error records. The fallback uses the shipped schema engine with
reference fetching disabled and cannot admit a rejected lock.
Ghostty candidate descriptor schema 2 retains every canonical dependency identity separately,
and overlay rebinding preserves the complete ordered closure. Regenerate schema-1 descriptors.
Historical review findings require all supporting commits to occur inside the exact candidate
range; an empty generated findings list still requires manual candidate source review.
The Ghostty lifecycle sets Zig cache paths on each child process before compiler bootstrap.
This supports Zig 0.16 and 0.17 without selecting global user caches or changing caller variables.
Owned temporary-cache cleanup rechecks containment and retries transient I/O/access failures
at most 20 times with 250 ms delays. Failed-fetch cleanup preserves the original failure;
it never terminates an independently owned compiler process.
Zig 0.17 builds additionally use the shared locked-package staging helper and `--system`:
undeclared transitive/lazy dependencies fail instead of downloading during compilation.
Terminal VT pair validation requires identical Zig versions unless the caller supplies the
exact reviewed `-ZigToolchainTransition <baseline>,<candidate>`. All other comparison gates
remain enforced; the result describes the complete runtime/toolchain upgrade. Contract tests
generate synthetic 200-sample pairs and do not depend on ignored historical benchmark archives.
Candidate overlay review validates saved P4 descriptors before reuse. To recover a legacy
schema-1 snapshot, regenerate the schema-2 descriptor and repeat the overlay command with
`-Phase4DescriptorPath` pointing to an unused file below the exact candidate root (for example
`candidate-descriptor.p4.v2.json` there). The old snapshot is preserved; the new snapshot is
created once and its candidate identity, complete binding digest and schema are checked on reuse.
Regenerating changed frozen inputs also requires a new snapshot path; repeated overlay rebinding
can change only the overlay portion of an existing frozen binding.
The selected P4 path must differ from both mutable outputs: the descriptor and
`candidate-overlay-review.json`. Comparison is case-insensitive after path normalization.
Artifact action upgrades also update `ReleaseWorkflowPolicy.Tests.ps1` pin
assertions and verify build, release, nightly, and qualification consumers together.
The exact-byte historical Gate0 workflow is excluded from Dependabot updates. Its older artifact
action pins are accepted only while the entire workflow matches its existing sealed digest;
current workflows continue to require their reviewed current pins.
The specification inventory admits the three exact reviewed I19 Done paths and
the exact I26 File Operations UI and [I27 safety-remediation](../Specs/Plans/Done/UI_FileOperationsSafetyRemediation_2026-10-01.md) plan paths; focused tests reject unreviewed
siblings. Admission does not establish completion of implementation or qualification
gates. ARM64 and ASan qualification remains separately indexed under WIP and is
not inferred from plan closeout.
It records each file's kind, public/internal visibility, lifecycle, purpose,
consumers, prerequisites, side effects, outputs, owning specification, tests,
exact replacement path, historical `manualEntryPoints`, and any required
retention `supportPolicy`.
Reviewed exceptions for legacy public filenames are explicit `namingPolicy`
fields; they are not precedents for new commands.
Validate it after any tooling change:

```powershell
.\Tools\Get-ToolInventory.ps1 -FailOnFindings
.\Tools\Get-ToolInventory.ps1 -Format Object |
    Where-Object Lifecycle -eq 'historical'
```

Every file directly beneath `Tools/` has an explicit manifest entry. A new
top-level file therefore fails validation until its ownership and use are
documented. The only directory rule is the conventional
`Tools/Tests/*.Tests.ps1` Pester lane; unusual tests and historical tests can
override that rule with explicit entries.

Shared-runtime cleanup tests execute both common MSBuild cleanup and the installed native
C++ cleanup task, including production Utility transitions; shared DLLs survive while owned
targets and private intermediates remain cleanable.

Current source-contract checks complement native behavior tests. The history-popup guard
requires a readable popup state and keyboard selection within the existing bounded wait;
separate diagnostic bookkeeping does not relax that success condition.
Clipboard-admission guards ignore formatting whitespace while retaining the admission-sequence
and no-terminal-consumption assertions. WinGet minimum-Windows checks resolve Monitor source
through the verified clean external pin; compatibility project directories contain no native owner.
The durable-state guard matches the complete publication call and overwrite policy with
formatting-tolerant whitespace; native durable-store tests establish runtime behavior.
ViewerSpace guards check the workspace action/layout menu order, unique static access keys,
embedded-only unknown-share resource and all 13 published Space frames with origin receipts. Its monotonic ancestor-total source guard complements the gated native tile test.
The `ViewerSpace nonactivating desktop observations` Pester group bans physical input
and activation writes in the UIA observer/fixtures, enforces process-filtered event
coverage with a bounded private drain, and keeps ambient-interference/negative-control
cases in the noninteractive native inventory. Native cases exercise those contracts;
source checks alone are not desktop behavior qualification.
File Operations guards bind bridge cleanup permission to its constructor argument order and
keep selected-root and descendant Keep Both grants separate, alongside native isolation and
matching-descendant reuse witnesses. Loopback guard refusals must fail; the reviewed reason-only
throughput result is admitted only with non-passing, non-skipping defaults and runner failure routing.

## Where to look

Foreground tests reuse the native `DirectedSelfTestInputWarning` in
`Tests/TestSupport/`: a large warning centered on the test app appears three
seconds before input and remains during the foreground suite or isolated case.
Pause keyboard and mouse input until it closes. Background lanes retain their
no-activation guards. The unified runner continues to own the desktop lease.
FileOperations children hold that lease for their foreground and UIA checks
while retaining no activation; only the exact documentation interaction case
opts into focus. Two reviewed exceptions run without the desktop lease under
`-Suite FileOps -NonInteractive`: exact, case-sensitive
`-CaseFilter DiscoveryScope_FolderLiveProgress` and
`-CaseFilter DiscoveryScope_MultipleFoldersLiveProgress`. Their real-copy
witnesses use direct owned-window hooks and WGC captures with the existing
no-activation guard. Broad suites, families, prefixes, wildcards, multiple-case
filters, casing near-misses and proof injections retain the lease. The lease
serializes governed tests, not independent apps.
Noninteractive planning and execution report the pending entry count even when
it is zero; an empty pending list must not prevent admitted cases from running.

The runner gives each FileOperations child process a fresh `LOCALAPPDATA` below
the selected run's `scratch/fileops-profile` directory, including classification
retries. Fake MTP journals remain inside that child's lifetime and cannot collide
with the caller's journal history. The parent environment is unchanged. Use this
runner for FileOperations qualification; a direct executable diagnostic must also
provide an isolated local-data directory under the marked TestSandbox root.

After a Full artifact writer, the runner byte-verifies the rebuilt profile and
refreshes its cached receipt binding before it computes downstream fingerprints.
The receipt ID and build-artifact component therefore describe the same verified
receipt; exact Resume can reconstruct that terminal artifact epoch.
Re-attestation also preserves the accepted dependency recipe. The shared build-evidence
helper captures the independently reopened SDK descriptor before receipt suspension,
closes its reader, and forwards that original input to the rebuild. Changed SDK binding
or Source fallback blocks the continuation before native readers.

| Location | Contents | How it is used |
|---|---|---|
| `Tools/` | Stable commands, machine contracts, two documented compatibility loaders, and sealed top-level history | Invoke commands by their documented path. New reusable implementation does not belong here. |
| `Tools/Modules/Auditing/` | Shared repository source discovery and audit primitives | Imported by source-audit commands. |
| `Tools/Modules/Build/` | Build locking, project selection, process/environment, vcpkg, version, receipt, and portable-evidence helpers | Imported by `build.ps1`, CI workflows, vcpkg tooling, test orchestration, and installer commands. |
| `Tools/Modules/Packaging/` | Release artifact, portable package, runtime dependency, and winget publication policy | Imported by installer and release workflows. |
| `Tools/Modules/Reporting/` | Shared test-run and source-line reporting primitives | Imported by stable reporting commands. |
| `Tools/Modules/Testing/` | Test inventory, archive validation, and canonical run-plan implementation | Imported by stable test commands and current contract tests. |
| `Tools/Modules/Tooling/` | Specification and Tools inventory governance | Imported by stable governance commands and focused tests. |
| `Tools/Tests/` | Pester policy and behavioral tests plus reviewed `TestSupport.psm1` | Executed through the current Tools Pester profile in `Run-AllTests.ps1`. |
| `Tools/TerminalEngine/` | Current selected-runtime helpers, dormant generic lifecycle support, and sealed Gate-0 history | Current runtime files are `active`, stable dormant generic-lock files are `compatibility`, and frozen candidate-selection machinery is `historical`. Do not infer currency from the directory alone. |

Lifecycle values have precise meanings:

- `active`: supported current behavior.
- `compatibility`: a stable legacy path retained for known consumers; new callers
  should use its `replacement` when one is named.
- `historical`: retained to reproduce or authenticate sealed evidence, not a
  current product workflow.
- `generated`: checked-in output owned by a named generator.
- `data`: declarative input consumed by tooling.

Historical retention is a closed manual graph. Every `historical` manifest row
must name one or more exact `manualEntryPoints`, limited to these reviewed
commands:

- `Tools/TerminalEngine/Invoke-HistoricalTerminalTests.ps1` runs the sealed
  historical Pester cohort.
- `Tools/Evaluate-TerminalEngines.ps1` reproduces the sealed evaluation.
- `Tools/Test-TerminalEngineRound4Closeout.ps1` reauthenticates Round-4
  closeout.

Each reviewed root names itself. Inventory validation rejects an orphaned
historical file, an unreviewed or missing path, and a path that does not resolve
to an explicit `historical` command entry.

Current rollback-notice coverage lives in `Tests/GhosttyRuntimeLifecycle.Tests.ps1`.
It checks the pinned notice closure and its documented atomic rollback unit;
sealed generic lifecycle tests retain their recorded bytes and archival contract.

Before running a command that downloads, deletes, modifies credentials, changes
firewall rules, accesses a device, or rewrites checked-in assets, read its
`sideEffects` entry in the manifest and its comment-based help.

## Common entry points

`Run-AllTests.ps1` keeps active execution beneath the marked `runs/<runId>` tree.
Each contained native self-test also leaves a unique `artifacts/native-process-exits/<guid>.json`
with its original signed process exit, PID, executable and UTC observation before result
normalization. After a negative exit from the original Commands child, the runner can print
`[selftest-commands-crash]` after containment closes. The console row associates the launch ID and
exit with a complete case boundary from the guarded Commands trace before desktop retirement or
archiving. The trace must be new or have changed file metadata since the prelaunch observation.
Missing/stale results can fail coverage independently of that exit. Retry
records are separate, write failures stop execution, and archive refusal preserves the records.
After children and owned-disk teardown finish, it verifies and renames the complete
tree into `evidence/completed-runs/<runId>` on the same volume. Summary/dashboard
links use that final location. Failed, skipped and interrupted witnesses are retained;
startup archives abandoned parseable runs instead of deleting their evidence.
Create-only records under `evidence/run-archive-records/<runId>` preserve the original
path mapping and verified inventory for recovery. Unsafe links, unresolved disks,
changed data, live owners and collisions retain the tree for review. Explicit cleanup
is still separate. Archive retention does not qualify a test or bypass exact Resume.

Archive security acquisition uses the already enumerated file/directory object and
the direct Windows ACL API, preserving the provider's complete SDDL. It avoids
per-entry provider setup while retaining all content/stream hashes, metadata,
fresh no-follow traversal, stable acquisitions and post-move verification.

Native build-policy controls also exercise the actual generated-version-header
task: unchanged content preserves incremental dependencies, while changed version
inputs invalidate them. The explicit counterfactual demonstrates the old rewrite
cost without invoking the C++ compiler.

| Goal | Command |
|---|---|
| Build the repository | `./build.ps1` (repository root) |
| Format the C and C++ files CI formats | `./format.ps1` (repository root); `./format.ps1 -Check` verifies without writing |
| Run the canonical tests | `./Tools/Run-AllTests.ps1 -Suite CI` |
| Run the full closeout suite | `./Tools/Run-AllTests.ps1 -Suite Full` |
| Measure the opt-in I26 presentation workload | `./Tools/Run-AllTests.ps1 -Suite FileOps -CaseFilter FileOps_IntegratedPresentationPerf` (see `Specs/Testing/Testing_PerformanceValidation.md`; paired evidence required) |
| Build the selected terminal runtime | `./Tools/Build-GhosttyTerminalRuntime.ps1` |
| Check the selected Ghostty runtime | `./Tools/Get-GhosttyTerminalRuntimeStatus.ps1 -Mode Locked` |
| Freeze and review an exact Ghostty candidate | `./Tools/New-GhosttyTerminalRuntimeCandidateReview.ps1` |
| Verify and stage I59 signed release inputs | `./Tools/Test-GhosttyVtReleaseArchives.ps1` |
| Validate a rederived Ghostty candidate overlay | `./Tools/New-GhosttyTerminalRuntimeCandidateOverlayReview.ps1` |
| Inspect test coverage | `./Tools/Get-TestInventory.ps1` |
| Validate repository guidance and inventories | `./validate.ps1` |
| Validate agent guidance | `./validate-skills.ps1` |
| Validate specification governance | `./validate-specs.ps1` |
| Verify the pinned RedMonitor client and tooling | `./Verify-RedMonitorClient.ps1` |
| Validate this inventory | `./Tools/Get-ToolInventory.ps1 -FailOnFindings` |
| Run raw cloc for solution directories | `./Tools/InvokeSolutionCloc.ps1` |
| Review archived performance runs | `./Tools/Show-PerfRuns.ps1` |
| Validate archived or paired Terminal VT evidence | `./Tools/Test-TestRunArchive.ps1` |
| Remove NTFS alternate streams | `./Tools/remove-ads.ps1` |

## Top-level inventory

This table is the concise human map. The manifest contains the full operational
contract and is authoritative when the table is intentionally brief.

| File | Role | Used by / use it for |
|---|---|---|
| `AnalyzeTestRuns.ps1` | Public test-run trend command | Manual historical timing/result analysis. |
| `Assert-AnalysisOutput.ps1` | Internal analysis output validator | The first-party MSBuild target verifies that the binary and intermediate directories belong to the selected analysis run. |
| `Audit-ComctlReportSurfaces.ps1` | Public UI source audit | CI and documentation drift checks for list-view/tooltip surfaces. |
| `Audit-RemainingWin32UiDependencies.ps1` | Public UI source audit | Inventory or reject Win32/GDI UI findings. Each allowance names the exact path, category, line pattern, owner and exit condition. Hidden File Operations fixture parents must match a reviewed title and popup style. Default output is structured findings with an information-stream summary. `-AsMarkdown` emits Markdown. |
| `Audit-VisibleNativeSurfaces.ps1` | Public UI source audit | CI and documentation drift checks for visible native controls. |
| `Build-GhosttyTerminalRuntime.ps1` | Public active runtime builder | Thin stable entrypoint for canonical Product builds and explicit isolated candidate builds; delegates validation, restore, build, and attestation to `GhosttyRuntimeLifecycle.psm1`, with native-command/lease progress separate from captured streams and one disposable compiler cache shared across authenticated dependency fetches. |
| `Build-LocalSdkCandidate.ps1` | Public local candidate builder | Builds the isolated Release application/plugin union from an independently hashed local DxUi SDK descriptor; grants no test or production acceptance. |
| `Build-TerminalEngine.ps1` | Dormant generic lifecycle compatibility command | Stable facade for `External/TerminalEngine/TerminalEngine.proj` and reviewed future-upgrade evidence; not the product builder. |
| `Clean-TestSandbox.ps1` | Public maintenance command | Lists or explicitly removes one exact run directory beneath marked `X:\RedSalamander.Perf`; it never touches historical outside-root locations. Apply protects live owners using the runner's PID-reuse policy. Preview/WhatIf/success exit 0; a failed removal returns `Status: Failed`, warns and exits 1. Review manually named runs and verify evidence preservation first. Removal never follows reparse points: junctions and directory symlinks are unlinked, and a run containing a volume mount point is refused whole (an administrator must remove the mount). A run that records a test-owned VHDX receipt is torn down first when elevated; unelevated, a VHDX kept detached after a failed FileOps suite is deleted with the run and any other receipt refuses the whole run with the receipt path and the exact recovery commands; a dry run warns. |
| `CompareTestRuns.ps1` | Public report command | Compares two archived self-test runs. |
| `Evaluate-TerminalEngines.ps1` | Historical Gate-0 command | Reproduces/authenticates the sealed multi-candidate selection; not a product build. |
| `Fold-Changelog.ps1` | Public changelog command | Engine shim of the pinned `.ci-engine` command. Folds pending fragments in the checkout it is given: the default branch's fold, normally through `Submit-ChangelogFold.ps1`, never part of a feature change; supports read-only -Check and -WhatIf preview. |
| `Release-Changelog.ps1` | Public changelog command | Engine shim of the pinned `.ci-engine` command. In a release-only change after every fragment is folded, moves the Unreleased entries under one `## <version> - <date>` heading; WhatIf is read-only. |
| `GenerateDebugIcons.ps1` | Internal asset generator | Regenerates checked-in debug-badged icon resources. |
| `Get-GhosttyTerminalRuntimeStatus.ps1` | Public read-only runtime status command | Validates the lock without network, observes official upstream/advisories, or freezes one explicit candidate; writes only below `.build`. |
| `Get-SpecInventory.ps1` | Public governance command | Validates specs/WIP/links and test inventory. Validation uses `-NoReports`; default catalog generation retains four reports below `.build`. |
| `Get-TerminalDependencyStatus.ps1` | Dormant generic lifecycle command | Explicit-lock validation and opt-in advisory checks for a reviewed future upgrade. |
| `Get-TestInventory.ps1` | Public discovery command | Derives test registrations, projects, Pester cases, and run-plan coverage. |
| `Get-ToolInventory.ps1` | Public governance command | Validates and renders `tool-inventory.json`. |
| `Get-VisibleTypographyAudit.ps1` | Public UI source audit | Finds visible typography paths outside the intended DirectWrite model. |
| `Invoke-ProjectCi.ps1` | Public hosted CI adapter | Runs compiler-free PR checks including the R0e source identity check, or admitted native roles with pinned dependencies, governed evidence and internal ZIPs. |
| `Invoke-R0ePairedValidation.ps1` | Explicit hosted paired diagnostic | Retains an immutable baseline build and five fresh Release R0e processes per side with strict raw-evidence validation; never qualifies Full coverage. |
| `Invoke-SanitizedMsbuild.ps1` | Public build diagnostic command | Runs contained MSBuild with normalized environment plus explicit profile/dependency coordination. |
| `InvokeSolutionCloc.ps1` | Supported manual compatibility command | Preserves hand-run raw cloc arguments while forwarding solution discovery to `Measure-SourceLines.ps1 -Scope Solution`. |
| `Manage-WindowsCredentials.ps1` | Public support command | Lists or, with confirmation, removes selected Windows credentials. |
| `Measure-SourceLines.ps1` | Public metrics command | Produces the categorized repository source-line report. |
| `New-GhosttyTerminalRuntimeCandidateOverlayReview.ps1` | Public candidate-overlay command | Proves clean apply, exact diff reproduction, review bounds, complete concern disposition, every newly added private ABI value's separation/parity, and candidate-descriptor binding below `.build`. |
| `New-TerminalEngineNotices.ps1` | Public packaging command | Generates deterministic terminal third-party notices. |
| `New-GhosttyTerminalRuntimeCandidateReview.ps1` | Public candidate-review command | Authenticates and freezes one explicit Ghostty commit into canonical provenance, inventory, ABI, security-review, and input-bound descriptor evidence below `.build`; Git queries permit long Windows paths within checkouts per invocation and preserve stderr separately from parsed metadata. |
| `Prepare-TerminalEngineUpgrade.ps1` | Dormant generic lifecycle command | Collects/finalizes explicit-lock future-upgrade evidence on a disposable runner. |
| `README.md` | Human inventory | This navigation and safety guide. |
| `remove-ads.ps1` | Public filesystem command | Canonical explicit NTFS alternate-stream removal. |
| `ResolveVersionForMsbuild.ps1` | Internal build command | Supplies synchronized version properties to MSBuild. |
| `Restore-DxUi.ps1` | Public dependency command | Restores the exact public DxUi source and isolated per-platform build inputs; optional advisory never advances the pin. |
| `Restore-RedMonitor.ps1` | Compatibility command | Read-only local client verification; no restore or build. |
| `Update-DxUi.ps1` | Public dependency-update command | Advances the DxUi lock only to a successfully validated main commit, then runs or explicitly skips Full product validation. |
| `Verify-RedMonitorClient.ps1` | Public client verifier | Read-only local command, header, and MIT notice hash verification. |
| `Update-RedMonitorClient.ps1` | Explicit dependency update | Fetches only the header and MIT notice at one full commit; writes their lock. |
| `Restore-TerminalEngineInputs.ps1` | Dormant generic lifecycle command | Downloads or verifies inputs only for an explicit reviewed generic lock. |
| `Run-AllTests.ps1` | Public canonical test command | CI/Full execution with profile-scoped build inputs and all test-generated local data beneath exact `X:\RedSalamander.Perf` on a selected fixed local drive. PR delegation may leave only late interactive standalone work. First initialization and alternate-volume FileOps roots require explicit opt-in; `path.local.alternate` can pin cross-volume coverage to one exact second-drive root. Optional per-machine resources come from `config\machine-resources.json` beneath the primary root. |
| `Run-MtpLiveCloseout.ps1` | Public opt-in device command | Runs MTP/PTP live-device closeout smoke and archives all local evidence beneath the selected `X:\RedSalamander.Perf` run. |
| `SanitizedEnvironment.ps1` | Internal compatibility loader | Preserves the frozen Terminal tooling path; current callers import `Modules/Build/SanitizedEnvironment.psm1`. |
| `Show-PerfRuns.ps1` | Public performance report command | Lists, compares, and trends archived performance evidence; mixed units for one metric fail closed. The FolderView preset separates `folder.sort_product_paint_us`, legacy `folder.sort_toggle_us` and inclusive writer attribution `folder.sort_jsonl_write_us`. |
| `Submit-ChangelogFold.ps1` | Public changelog command | Engine shim of the pinned `.ci-engine` command. Folds the default branch's fragments in a temporary worktree outside the caller's checkout, verifies an exact fold and opens the fold pull request; -PushOnly leaves the pull request to the caller and -WhatIf pushes nothing. |
| `TerminalEngineEvaluator.psm1` | Historical Gate-0 module | Sealed candidate collection/finalization implementation. |
| `TerminalEvidence.psm1` | Historical evidence module | Authenticates sealed terminal evaluation records. |
| `Test-TerminalEngineRound4Closeout.ps1` | Historical closeout command | Reauthenticates the frozen Round-4 selection evidence. |
| `Test-Changelog.ps1` | Public read-only validator | Engine shim of the pinned `.ci-engine` command. Validates pending fragments and checks the changelog. With `-Base`, it accepts the exact fold or generated release transition. `-RequireFolded` verifies a finished fold. |
| `Test-ChangelogWorkflow.ps1` | Internal tooling fixture entrypoint | Engine shim of the pinned `.ci-engine` command. Runs shared behavior fixtures (local Git repositories and a bare remote) in the existing marked sandbox through the Changelog Pester adapter. |
| `Test-GhosttyVtReleaseArchives.ps1` | Public runtime verifier | Checks signed VT source and dependency archives against the reviewed record, then stages verified source, offline Zig packages, and the reviewed overlay. |
| `Test-TestRunArchive.ps1` | Public evidence command | Validates changed, staged, complete, or paired Terminal VT `Specs/TestRuns` archives, including area schemas and identity/performance bindings; the public ancestral snapshot supplies missing implicit relocation-baseline identities. |
| `TestRunPlan.ps1` | Internal compatibility loader | Preserves sealed historical test paths; current callers import `Modules/Testing/TestRunPlan.psm1`. |
| `tool-inventory.json` | Tooling-governance data | Machine-readable contract consumed by the validator and tests. |
| `validation-impact.json` | Trusted-validation policy data | Reviewed path-to-impact/build mapping, including executable `Specs` data; specific rules accumulate and unknown relevant JSON/JSON5 widens to Full. |
| `Verify-NoSubclassManager.ps1` | Internal policy command | Rejects production use of the retired SubclassManager pattern. |
| `Verify-TerminalEngine.ps1` | Dormant generic lifecycle command | Verifies explicit-lock generic outputs for historical or reviewed future-upgrade use. |

## Implementation module map

Top-level commands are intentionally thin. These modules own reusable behavior;
the machine inventory carries their complete consumers, effects, outputs, owners,
and focused tests.

| Module | Responsibility |
|---|---|
| `Modules/Auditing/RepositorySourceScanner.psm1` | Deterministic repository source discovery and match scanning with repository-relative exclusions. |
| `Modules/Build/ArtifactOperationLock.psm1` | Profile artifact, platform-scoped vcpkg-root, and packaging coordination with native immediate-child-authenticated delegation, scoped contamination, path-qualified residual-process policy, reparse-safe guarded output paths, and same-directory atomic file publication. |
| `Modules/Build/BuildProjectSelection.psm1` | Solution project selection and transitive dependency resolution. |
| `Modules/Build/BuildEvidence.psm1` | Manifest-derived artifact/runtime closure, legacy/current vcpkg app-local path normalization, complete Ghostty lock/build-input identity, measured test-surface identity, canonical compiler/linker/RC/SDK identity, verified immutable receipts with idempotent same-projection publication that retains first-record bytes, receipt-derived portable payload staging/import, and final output rendering. |
| `Modules/Build/DxUiDependency.psm1` | Silent captured no-window read-only Git identity/status and local consumer compiler-host metadata without artifact delegation; exact-pin public restore (Git long paths, sparse checkout, failed-restore cleanup), API-revision gate, compiler/SDK/CRT identity, source cleanliness, bounded update notice with red/yellow severity, linked-module provenance and package sidecar verification. The pinned upstream identity helper has a separate native-launch contract. |
| `Modules/Build/DxUiPaths.psm1` | Short source/output locators with full-identity collision refusal and native compiler-policy digests. |
| `Modules/Build/RedMonitorClientTools.psm1` | Validates the immutable RedMonitor command bundle before invoking a tool. |
| `Modules/Build/RedMonitorDependency.psm1` | Resolves consumer-owned source-contract paths and rejects obsolete viewer ownership. |
| `Modules/Build/DxUiUpdate.psm1` | Validated DxUi-main selection, atomic product-lock update, and caller-selected product validation. |
| `Modules/Build/MSBuildInvocation.psm1` | MSBuild launch planning and one diagnostic-header classifier for streaming colors and captured-log counts, including unnumbered warnings/errors. |
| `Modules/Build/ProcessStreaming.psm1` | Live stdout/stderr subprocess execution with the contained process PID in its timeout diagnostic. |
| `Modules/Build/SanitizedEnvironment.psm1` | Canonical environment normalization with distinct null-removal and present-empty child overrides, kill-on-close contained process launch (the job also applies `SEM_NOGPFAULTERRORBOX`, so a crash ends the process without a Windows Error Reporting dialog), and local current-parent identity. |
| `Modules/Build/VcpkgInstallSafety.psm1` | Pinned tool/baseline bootstrap and process-local hosted integration, manifest floor/override validation, safe triplets/merge paths, and the default-MSVC-toolset overlay shared by installer and build. |
| `Modules/Build/VcpkgToolCheckout.psm1` | Complete vcpkg checkout for the pinned DxUi installer (the consumers' shared copy), run before it in the restore's contained child process. |
| `Modules/Build/VcpkgToolIdentity.psm1` | Pinned vcpkg executable attestation. |
| `Modules/Build/Versioning.psm1` | Atomic locked version resolution/persistence and validated diagnostics plus pure explicit package-version construction. |
| `Modules/Packaging/PortablePackageSmoke.psm1` | Clean-extraction package smoke plus receipt-bound Ghostty identity, notice, and native load/free validation. |
| `Modules/Packaging/ReleaseArtifactPolicy.psm1` | Portable ZIP names, architectures, completeness, checksums, and fail-closed distributable test-surface checks. |
| `Modules/Packaging/RuntimeDependencies.psm1` | Central runtime-dependency manifest resolution and validation. |
| `Modules/Packaging/WingetPrPublication.psm1` | Deterministic winget publication state and pull-request operations. |
| `Modules/Reporting/SourceLineMeasurement.psm1` | Shared solution source discovery for line-count commands. |
| `Modules/Reporting/TestRunReporting.psm1` | Shared archived-run discovery, summaries, and formatting. |
| `Modules/Testing/GitMetadataCapture.psm1` | Internal engine-free Git line/stdin capture shared by archive and fingerprint metadata; explicit UTF-8 stdout, inherited stdin and diagnostic decoding, no imports or artifact authority. |
| `Modules/Testing/HostedTestDesktop.psm1` | Hosted desktop diagnostics, pinned WSL package readiness on hosted native ARM64, display restoration, pure input-fixture selection and a leased owned desktop boundary. |
| `Modules/Testing/HostedDiagnosticEvidence.psm1` | Validates the fixed filtered hosted diagnostic selections and their source-bound evidence. |
| `Modules/Testing/R0ePairedValidation.psm1` | Validates the reviewed R0e source projections including untimed fixtures, closed raw sample archives and fixed same-machine paired comparison. |
| `Modules/Testing/TestInventory.psm1` | Source-derived test registration plus stable-ID/policy/resource run-plan inventory. |
| `Modules/Testing/ScopedTesting.psm1` | Native test inventory and contextual source naming. |
| `Modules/Testing/TestInvocation.psm1` | Self-test, Pester, and build invocation parameters, bounded Pester failure/skip case normalization, and result classification. |
| `Modules/Testing/TestQuarantine.psm1` | Quarantine policy parsing, status, and metadata-preserving repair planning. |
| `Modules/Testing/TestMachineResources.psm1` | Schema validation, non-secret capability digesting, and scoped environment projection for per-machine Connection Manager, SMB, MTP, and alternate local-root resources. |
| `Modules/Testing/TestRunArchive.psm1` | Archived evidence structure/content validation, area-schema dispatch, complete JSONL validation, and paired Terminal VT admission comparison. |
| `Modules/Testing/TestRunPlan.Common.psm1` | Stable plan entries, canonical validation-plan digests, path normalization, run identities, and process snapshots. |
| `Modules/Testing/TestRunPlan.psm1` | Canonical compatibility facade that preserves the established exported function surface, including `Assert-RSTestQuarantineClean` for runner admission. |
| `Modules/Testing/TestRunSummary.psm1` | Legacy v1 plus verified composite v2 summaries, verdict axes, the canonical 0..5 terminal-state mapping, case history, dashboard, JSONL, and step-summary rendering. |
| `Modules/Testing/TestSandbox.psm1` | Fail-closed exact `X:\RedSalamander.Perf` authorization, ownership markers, fresh uncached reparse-component checks, `New-RSTestSandboxLink` (the only governed creator of test junctions, symbolic links and hard links, refusing any link that would live or point outside one marked sandbox), run contexts, cleanup planning, stale-run removal that never follows reparse points (links are unlinked; a run with a volume mount point is retained whole), the per-run test-owned VHDX fixture (elevated provisioning that proves the attached disk is the blank file-backed VHDX before formatting and the volume is its own before mounting, a durable receipt before mounting, reverse-order teardown that can keep a detached VHDX as evidence, and receipt-aware cleanup that retains a run when not elevated unless its disk is already detached), and live-owner-consistent disk audits. |
| `Modules/Testing/TestSuitePlan.psm1` | Declarative stable-ID suite construction, governed Commands families, exact no-activation witnesses including identity-interlock waiting and main-menu architecture, and selected-profile artifact-mutating Pester coverage. |
| `Modules/Testing/ValidationFingerprint.psm1` | Exact canonical JSON/digests, streaming read bounds, atomic replace or create-only record I/O, timed base/index/worktree snapshots, one-time receipt-closure binding, and versioned component-aware entry fingerprints. |
| `Modules/Testing/ValidationEvidence.psm1` | Schema-validated normalized terminal results, atomic hashed/quota-bound result artifacts, immutable content-addressed decisions/evidence/promotions, one exact direct-child run resolver and semantic promotion loader shared by Resume/summary/history/prune provenance, crash-safe artifact epochs/read barriers, interruption repair, and identity-bound pruning. |
| `Modules/Testing/ValidationImpact.psm1` | Governed impact-manifest/build-graph validation and deterministic shadow or enforced Affected decisions. |
| `Modules/Tooling/SpecInformationArchitecture.psm1` | Specification inventory, WIP indexing, consistency, canonical inline/fenced Markdown masking for links/headings and bounded conservative provenance comment-delimiter masking, and exact reviewed Done-plan/capture-companion admission, including the 2026-10-16 File Operations card hierarchy record, with unreviewed sibling rejection. |
| `Modules/Tooling/ToolInventory.psm1` | Tools manifest reconciliation, validation, and rendering. |

## Adding or changing a tool

Trusted validation commands:

```powershell
.\Tools\Run-AllTests.ps1 -Suite Full -ValidationMode Fresh -TestRoot D:\RedSalamander.Perf
.\Tools\Run-AllTests.ps1 -Suite Full -ExplainPlan
.\Tools\Run-AllTests.ps1 -Suite Full -ValidationMode Fresh
.\Tools\Run-AllTests.ps1 -Suite Full -ValidationMode Resume -ResumeFrom <run-id>
.\Tools\Run-AllTests.ps1 -Suite Full -ValidationMode Affected -ImpactBase <commit-ish>
.\Tools\Run-AllTests.ps1 -Suite Commands -CommandsFamily file-operations
.\Tools\Run-AllTests.ps1 -Suite FileOps -CaseFilter FileOps_SmbMixedMove -NonInteractive
.\Tools\Run-AllTests.ps1 -Suite FileOps -CaseFilter FileOps_SmbBridgeNestedCopy -NonInteractive
```

Fresh is the default and final-closeout mode. Resume reuses exact promoted evidence only.
Affected and Commands-family runs are iteration surfaces whose repository verdict is
`NOT_EVALUATED`; Commands families remain non-cacheable while they share the monolithic
application payload.

Keep stable public paths thin. Put reusable implementation in a purpose-named
module directory, and preserve an existing path as a compatibility shim when a
known build, CI, documentation, or user-facing consumer depends on it.

In the same change:

1. Add or update the manifest entry, including an explicit `prerequisites` array.
   Do not rely on the Pester directory rule for an unusual lifecycle or owner,
   and never copy a legacy `namingPolicy` onto a new command.
2. Add complete comment-based help to public commands, including side effects and
   generated outputs.
3. Add focused Pester coverage and name it in `tests`; an active entry must not
   rely only on a sealed historical test. Use `[]` only when no useful automated
   contract exists.
4. Update this concise map when the top-level surface changes.
5. Give every `compatibility` record a concrete `supportPolicy`; `replacement`,
   when non-null, is one exact existing repository-relative `Tools/` path, never
   prose.
6. Update the owning normative specification when behavior, public parameters,
   lifecycle, or consumer contracts change.
7. Run `Get-ToolInventory.ps1 -FailOnFindings` and the focused Pester suite before
   the canonical repository test gate.

Do not delete a no-caller script based only on text search: manual support commands,
asset generators, MSBuild entry points, and frozen evidence can have intentional
non-code consumers. Mark the lifecycle and known audience first, then follow the
retirement contract in the tooling-governance specification.

## Published documentation capture guard

Application foreground requests use `Common::RequestForegroundWindow`: no-activation
scopes decline them before entering User32, while ordinary interactive calls retain
their Win32 behavior. Source contracts ban direct bypasses in application production
code and recognize this wrapper in all physical-input/activation-write bans.

The exact Commands case `cmd_product_documentation_gallery` captures static
Search, Preferences, plugins, connections and Command Palette examples from
private synthetic settings. It uses the runner's no-activation guard and owned
foreground observer without global input or a desktop lease. Broader filters,
case variants and proof injections retain the ordinary Commands classification.
The exact Commands case `cmd_directory_cache_invalidation_during_enumeration_is_retained`
also admits `-NonInteractive`: it validates cache cancellation with an owned
sandbox and synthetic blocked I/O, without physical input or foreground assertions.
The admission requires that exact case filter and no flaky/order proof injection;
all broader or modified selections retain the ordinary Commands classification.
The exact `folderView_drop_integrity_guards` case also admits `-NonInteractive`
with those restrictions. It supplies synthetic drop data and owned client coordinates
to FolderView while the no-activation guard is active.
The exact `cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation` case admits `-NonInteractive`
under the same restrictions. It dispatches the archive commands programmatically
with owned inputs and a test prompt answer.
The exact `cmd_pane_batchRename_admission_worker_owned_cancellable` case uses
owned provider fixtures and a posted close message to verify worker cancellation. The exact FileOps
`Delete_IdentityLessPinnedTreeArchiveWriter` case submits Pack and Delete through owned task controls.
Both admit `-NonInteractive` with the activation guard held.
The exact `cmd_pane_changeCase_task_payload_truth` case admits `-NonInteractive` with the same guard
for its posted task-payload and receipt checks.
`ViewerPETests TestViewerDocumentationGallery --no-activate` captures generated
viewer fixtures; `TestViewerSpaceLifecycleCaptures --no-activate` covers Space.
These focused captures do not qualify keyboard interaction or a Full run.

Historical review guards preserve the exact July campaign roster and routing provenance while later reviews require their own bounded commit, date, historical banner and live-index link.

`Tests/DocumentationDriftContracts.Tests.ps1` runs through the current tooling
profile. It binds the ten public File Operations PNGs to adjacent native capture
provenance, matching SHA-256, invented fixture paths, no activation and a recorded
complete-frame review. The guard rejects unreviewed byte replacement; it does not
perform visual privacy review for the publisher. The authoritative rules are in
[Testing_SelfTests](../Specs/Testing/Testing_SelfTests.md#documentation-screenshot-scenarios).

The exact static product gallery also covers eleven utility/shortcut forms, three
shell-free native Terminal layouts and five loopback/fake-provider browse scenes
(45 scenes in total). `ViewerPETests TestViewerVlcDocumentationPlayback --no-activate`
adds real playback/pause of generated silent media; publication requires a present
identified VLC runtime and passing decoder observations, never a skip.

## Changes workflow

Feature changes keep their fragments. `Submit-ChangelogFold.ps1` generates a separate fold PR from the default branch. `Test-Changelog.ps1 -Base` verifies the exact fold or generated release transition against its base.
The five project commands use the shared implementation at the pin in `.ci/project.json`. The Changelog Pester adapter runs shared fixtures in the marked test sandbox. [Changes contract](../Specs/Core/Core_Changes.md)

Verify-RedMonitorClient.ps1 is also called by direct Common MSBuild; Update-RedMonitorClient.ps1 downloads exactly the public header and MIT notice at an explicit full commit.

Hosted MSVC provisioning uses the existing contained streaming-process module for
the signed GUI installer, preserving argument boundaries and actual exit status.
It waits at most 45 minutes, retains stdout/stderr under RUNNER_TEMP, accepts only
0 or reboot-required 3010, then verifies the required compiler/ASan/SDK/LLVM tools.
A real GUI fixture exercises delayed completion, Unicode/spaced arguments and
0/3010/failure exits without installing software; local -VerifyOnly remains read-only.
Workflow-selected VS18 MSBuild may live in a custom/temporary installation root;
build discovery checks its real binary version/identity and standard host layout,
then applies the required compiler/SDK policy independently of the parent name.


The repository-root `format.ps1` is the format command; `format.ps1 -Check` verifies without writing and lists every file that needs formatting. It takes clang-format from `Install-CiFormatter` in the pinned `.ci-engine` (cached under `.build/shared-format`) and covers the files CI formats: the eight C and C++ extensions under the `formatRoots` of `.ci/project.json`, minus its `formatExclude`. The repository keeps no formatter pin or installer of its own. `format-all.ps1` remains for one release as a deprecated wrapper (`-WhatIf` runs `format.ps1 -Check`). `Tests/BuildReproducibility.Tests.ps1` covers both with the owned formatter probe and downloads nothing. See `Specs/Build/Build_Toolchain.md`.

The six retired August advisor-survey records have individual exact Done-path admission with date-sibling and companion rejection. Their current documentation remainder is indexed as I58; archive admission does not close its remaining work or establish product qualification.

## Archive inventory after source migration

Archive inventory preserves unchanged pre-contract evidence through immutable Git ancestors, including
the parentless import baseline documented in [the archive contract](../Specs/TestRuns/README.md).
New or edited evidence retains the size, schema and identity gates; unavailable ancestry validates all
tracked files. Hosted native checkout keeps complete public history so this inventory check executes.
Changed evidence uses public origin/main before the legacy origin/master fallback.

Local builds and native CI use the pinned VcpkgInstallSafety bootstrap and vcpkg-install.ps1 for the selected platform. The installer preserves incomplete tool directories and holds the platform dependency lock. MSBuild reads the restored headers and explicit link inputs. See Specs/Build/Build_Toolchain.md and Tools/Tests/VcpkgBootstrap.Tests.ps1.

Qualified Release SDK inputs use the optional build descriptor and the sealed native receipt. Artifact reuse and separate installer packaging reopen the original authenticated dependency input; Source portable attestations refuse SDK recipes. See [the build contract](../Specs/Build/Build_Toolchain.md#qualified-pinned-dxui-sdk-inputs).

Production-only builds consume BuildProjectSelection.psm1's complete SolutionTarget
names, retaining nested localization/resource and plugin targets. The helper rejects
invalid nesting and target collisions before compilation. Focused tests include an
actual MSBuild solution traversal with nested and reserved-name fixture projects.

Visual Studio metadata queries in the standalone DxUi restorer, root build discovery, and
vcpkg installation discovery use the existing contained no-window streaming backend
through Invoke-RSCapturedProcess. Stdout, stderr and actual exit remain separate;
the root build retains discovery fallback. This does not change interactive MSBuild
or installer inheritance and does not identify a historical console creator.

Background Git provenance and build-graph reads follow the existing no-window metadata boundary. Engine-independent scope/inventory/archive transports retain their raw, line or ordered-stdin contracts without importing the restored engine; the exact private exceptions are cataloged in Specs/Core/Core_SharedHelpers.md. Provisioning Git writes retain the existing dependency lock and delegated streaming authority; interactive installer/build payload routing is unchanged. Focused controls reject unsafe launch policy before a child starts. These changes establish no historical console creator or product/desktop acceptance.

Known Git stdout uses explicit per-child UTF-8. The optional shared stdout decoder leaves non-Git/default and stderr behavior unchanged; no global console encoding is changed by production tooling. Unicode Git path controls cover CP437 and UTF-8 callers.
### Native metadata and fixture launch boundaries

The shared Git reader serves read-only Ghostty status and candidate inventory, with an
optional command-local global-option prefix and unchanged default transport semantics.

Scheduled tooling fixtures use the explicit `TestSupport.psm1` native helper and its Git
UTF-8 specialization. The native formatter factory creates an owned CUI probe and audit
records that stand in for clang-format in the `format.ps1` tests, with Windows PowerShell
managed compilation required only by those test cases.
The metadata capture tests verify that each exact launched child has exited before the launcher
releases its process handle.
Versioning concurrency fixtures retain asynchronous Hidden launches and exact process
ownership. The real installer batch keeps its inherited production routing; fixtures
execute that same batch through the private no-window test seam. See the owning build
and tooling governance contracts for authority and qualification boundaries.

The internal BuildConsoleCheck borrows only a validated existing canonical active runner
context, including a runner parent, without archiving it. Standalone use owns/archives its
current-PID run and preserves validation plus archive errors. Explicit ScratchRoot/shared
fixtures keep caller ownership. The copied-module Pester fixture starts a contained
no-window child using the runner's PowerShell executable via `TestSupport.psm1`, so its
alternate module paths stay out of the Pester process. See [fixture lifetime](../Specs/Build/Build_ConsoleAndPaths.md#build-console-fixture-lifetime).
