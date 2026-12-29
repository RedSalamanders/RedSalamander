# SelfTest Specification

ViewerPETests reserves fatal evidence in its acquired marked run's artifacts/ViewerPETests/crashes
directory before COM initialization. The owned exception filter remains live through apartment teardown.
An unhandled fault keeps its original failing status and retains a minimal minidump with thread and
unloaded-module metadata plus a fixed 64-byte little-endian record: magic0x5253564352415348, version1,
process ID, thread ID, exception code, address, dump-written flag and Win32 error (eight uint64 values).
Normal completion removes only that process's unused reserved files. No product crash marker, AppData
write, dialog, debugger attachment or foreground acquisition is part of this test policy.

The registered TestViewerHarnessCrashPreservesOwnedEvidence case launches only its exact private
noninteractive crash control inside the existing contained child runner. Only that typed control may expect
an AV exit. Its new owned record, actual minidump exception stream, thread and address must agree; expected
crash status never authorizes another failed child or substitutes for ordinary viewer qualification.
Original crashes without dumps remain failed and unexplained until causal evidence is obtained.

Selected native builds retain runtime fixtures through the test projects' actual
build dependencies. Viewer PE tests inspect the application/Common PE files as
well as loading viewer plugins; plugin contract tests load their complete plugin
roster and the Terminal satellite. These inputs must be built and attested before
execution, including on a clean profile. Missing fixtures fail the existing test
assertions; they never become skips or narrower coverage claims.

Canonical native plan entries declare their reviewed build producers. Affected
selection uses those bindings before compilation and verifies the complete selected
runtime receipt afterward; Fresh Full and exact Resume retain their full profile.
No-build/zero-entry decisions perform only applicable compiler-free ownership checks
and return NOT_EVALUATED without a native artifact lease or a reusable test seal.
The owning acceptance rules are in [Testing_RunEvidence.md](Testing_RunEvidence.md)
and [Build_Toolchain.md](../Build/Build_Toolchain.md).

Runner console diagnostics announce File Operations profile allocation, test-owned
volume preparation, interactive session-lease waiting and contained process start
before the relevant operation, then report its monotonic elapsed milliseconds.
These phase costs separate preparation/waiting from native case execution; they do
not alter deadlines, lease ownership, focus restoration, assertions or acceptance.
Preserve the parent console log when investigating a prelaunch gap. A start without
a matching completion line identifies an unfinished phase, not a diagnosed cause
or a successful test. These observations alone are not a controlled speed comparison.

Direct native self-test launch diagnostics distinguish original execution, inventory
and each existing classification mode with a per-launch join ID. Record actual PSI
no-window/hidden/redirection flags, requested desktop, the retained launch object's
PID and exact-job query result, native exit, redirected-stream drain and successful
return from containment close. Creation identity remains unavailable when that
object does not already expose it; diagnostics MUST NOT open another process or
handle to enrich these rows. Hosted boundary action return, retirement attempt,
successful restoration and retirement failure remain distinct console phases.
These observations grant no admission or acceptance authority, do not change
timeouts or assertions, and cannot identify a foreign Terminal's creator. Missing
rows do not establish background absence; containment-close return alone does not
prove descendant quiescence. Failure enrichment keeps its existing separate scope.
Nonfatal identity, formatting or host-sink errors MUST NOT replace the native exit
or captured action/retirement error. Before-close and before-retirement diagnostics
sit inside cleanup-guaranteeing `finally` boundaries. Fatal diagnostic exceptions
retain the existing propagation policy after owned cleanup; a successful-close row
is emitted only after the close call returns.
Read the retained object's identity fields through their explicit property
accessors, since PowerShell adapted reads can silently turn a throwing CLR or
script getter into null. Unwrap invocation wrappers before classifying the cause:
an ordinary getter failure is unavailable with its error code, while fatal causes
retain propagation after owned cleanup. A missing property or a successful null
read remains unavailable without manufacturing a getter error.
Invocation unwrapping MUST stop at an aggregate or fatal exception, then inspect
every aggregate branch; following only its first inner exception can hide a fatal
sibling. If a fatal diagnostic and
an earlier native/listing/action/retirement error coexist, retain both through
cleanup aggregation. Native exit records precede exit diagnostics. A fatal setup
diagnostic retains the original setup ErrorRecord in `RSHostedSetupPrimaryError`
exception data while preserving the fatal exception instance. Process-scope and
desktop disposal are both attempted, and independent disposal errors remain in
the propagated error chain.

The File Operations apply-to-all convergence fixture holds one named per-item worker before its
checkpoint until another worker publishes the conflict prompt, then witnesses the real non-owner
wait before holding the prompt for 250 ms. It retains four conflicting files, one cached prompt,
at least 100,000 microseconds of measured checkpoint convergence, and the scaled 120-second case
deadline. The test snapshots Local configuration, selects four workers, and restores configuration;
cleanup releases the cancellation-aware, 120-second worker gate before cancelling and draining tasks.
The fixture also scopes the shared transfer limit to four and restores its prior value after the
case, or after worker drain on failure, so a serial user preference cannot prevent the peer witness.

The explicit hosted CommandsHandoff and FileOpsVolumes diagnostic scopes each select one fixed
case and retain filtered NOT_EVALUATED repository coverage. The adapter verifies the selected
case and every setup/cleanup result, quarantine state and source-bound build receipt before
accepting filtered runner exit 2; these diagnostics never stand in for Full qualification.

## Hosted qualification prerequisites

Shared-transfer admission controls preserve a nondefault process-wide limit across private
`FolderWindow` settings attachment and detachment. Intentional scheduler fixtures apply their
limit explicitly and restore the original. Conflicting-task overlap observations read both active
admissions under the scheduler's queue lock, rather than combining separate worker-state reads
across a serialized handoff. Exclusive-fairness controls exercise the real admission boundary with
spare shared capacity, an older exclusive waiter and a later independent transfer, retaining drain,
cancellation and ineligible-waiter controls. These focused checks do not establish Full qualification.

Destructive File Operations shutdown fixtures use a private real `FolderWindow` and
its own engine and completion HWND. Retire the shutdown callback and the actual
popup HWND before releasing that owner; a null owner-held popup lease alone does
not prove the window closed. Failed retirement preserves the owner, providers and
scratch and prohibits subsequent family reuse. Never clear the production
completion-shutdown flag to reuse an engine. The popup lifetime case preserves
shared retained completion paths, identities and action payloads across private
shutdown and then requires a real Copy to be admitted and completed by the shared
engine. Shared selftest completion bookkeeping accepts the actual originating
`FolderWindow`, because task IDs are local to an engine; late private callbacks
must not replace a shared completion with the same numeric ID, even after private
task retirement. Strict-empty clipboard-ready token fixtures likewise use their
own real owner and engine, retaining the existing empty-state, payload, barrier and
replay assertions without dismissing legitimate history left on the shared owner.
The two hidden Static parents have exact path, title, flags and geometry classifications
in the remaining-Win32 audit; visible or wrong-path variants remain rejected.
Exercise these boundaries in predecessor order as well as isolated selection;
filtered successes do not qualify the broad shared-process suite.

`R4A02_LiveOutputGuardChoices` uses a provider-native directory publisher whose child handles have
closed before its top-level completion pause, so Skip, Queue, destructive consent and publication-index
overflow still reach the actual warning and mutation gates. Its directory copy explicitly enables
recursion and an unexpected pre-publication prompt fails immediately. Conflicting Copy jobs retain
the peer identity, Queue and Cancel assertions while rejecting Run concurrently. A separate qualified single-file bridge
control retains its publication authority, requires Local Delete preparation to fail with
`ERROR_SHARING_VIOLATION` before either gate, proves both files remain byte-equal, and releases the
publisher to successful completion. The sharing failure does not replace warning coverage.

No-activation path-detail fixtures check pending initial text focus before UIA Invoke, because Invoke
may focus its button. Escape coverage distinguishes fully virtualized cards from retained cards with
clipped actions. The latter proves card/viewport intersection and actual retained action bounds
outside the DPI-converted viewport independently of the binding under test. The scalar test-only
decision-action bounds getter observes the hosted buttons without rendering, activating or dispatching.
The two-pending-conflict witness establishes its visible Cancel setup with a new hosted render,
the exact live task and prompt generation, and fully visible measured bounds within the existing bounded
wait. A paint request alone is not proof that a retained frame was prepared. Setup records focus, scroll
and geometry before and after focus, then reacquires the exact provider; the subsequent Options baseline
and synchronous decision-binding assertions still permit no intervening hosted render. Setup must fail
if clipping persists after rendered frames rather than weakening visibility or repairing it by explicit scrolling.

The unified CI adapter runs the normal CI suite after a test-enabled Release build on both native
architectures; Full and ASan remain explicit manual qualifications. See
[Build_UnifiedCI.md](../Build/Build_UnifiedCI.md) for event routing and the global production barrier.
Canonical Pester entries require Pester 3.4.0 setup/assertion semantics. The hosted adapter provisions
that exact dependency, and the runner imports it explicitly before Pester execution. Seeded ASan
detector proof remains mandatory before ordinary ASan contracts can pass.

The shuffle artifact consumer restores the exact locked DxUi source before portable attestation import.
Portable outputs alone cannot satisfy `Get-RSDxUiSourceIdentity` at receipt use. Keep the existing
same-workflow producer/run/source/toolchain checks and byte-for-byte output verification intact.
The hosted display wrapper propagates exceptions and restores the original mode. Its callers check
the native child's exit status inside the protected action and throw on any nonzero result; parent
PowerShell scope state cannot stand in for that result. Report success only after restoration.

## Sorting paint measurements

The 5,000-file `folderView_perf_sort_toggle_stress` uses the versioned
`product_paint_v2` protocol defined in
[performance validation](Testing_PerformanceValidation.md). Its measured wait
dispatches only an existing product paint and never forces warm-up, invalidation
or resize. A no-op does not manufacture a frame. A changed sort needs a new
successful presentation; the test-only lifetime counter advances only on `S_OK`
from either swap-chain presentation path, not on attempted, failed or occluded
renders. `folder_view_sort_product_paint_contracts` exercises changed/no-op sorts,
an invalid target, failed EndDraw/Present, occlusion and subsequent successful
paint without synthetic warming inside observation. Preparation remains outside
timed operations and uses the existing owned-window/desktop-lease rules.

The separate `folderView_perf_sort_toggle_legacy_warm_control` retains the former
warm-render sequence and `folder.sort_toggle_us`. Its fixture and ten requests
remain the same. Preserve both protocols' exact metrics/artifact identity; a
lower v2 measurement is not evidence of a production optimization.

The sort recorder also retains per-request `jsonlWriteUs` and `jsonlWriteCalls`
and emits `folder.sort_jsonl_write_us` (`value0`: calls, `value1`: renders).
Test-only snapshots before and after the existing timer observe this thread's
cumulative inclusive writer time; other threads' writes are not added, although
contention waiting inside this thread's writer is included. The companion metric
is emitted after timing and does not change `product_paint_v2` boundaries or
remove recording work from the measured span. Use identical observation in both
baseline and candidate. Reads never acquire the writer lock: they use thread-local totals and lock-free published resource counters, so pre-timer observation cannot hide writer contention. It does not measure uncaptured UI latency or CPU time.
`folderView_perf_jsonl_writer_contracts` independently covers complete schema,
all JSON controls, Unicode/malformed UTF-16, the 255/256/257-character ASCII fast/fallback boundary, numeric extremes and counter units,
immediate reads, concurrent writers, oversized scratch release, disabled capture,
metadata reuse and clear/reconfigure after same-path rotation. It restores the
original capture configuration on every exit and uses an owned test sandbox.

## Product documentation gallery

The exact Commands case `cmd_product_documentation_gallery` is static presentation
coverage for virtual dual-pane workspace modes/themes, Search results/empty states, every Preferences category, plugin
configuration, Connection Manager and Command Palette. It MUST use a private
settings draft with invented profiles, fixed demonstration paths, the existing
no-activation blocker and process-owned foreground observer. It MUST NOT start
searches, connect to real endpoints, execute shell commands or write global input. Only that
case-sensitive exact selection without proof injections may omit the desktop
lease; broader Commands selections keep their existing activation contract.
The Change Case capture opens the product prompt through the guarded presentation entry point.
It uses display-only inputs and closes the prompt after capture. The separate scheduled Rename
cases exercise the Files-menu and provider admission contracts. In a broad
Commands run, the gallery hides only the already-leased owned main window and
installs a local activation blocker for its captures. Other cases retain their
normal warning, isolation and foreground assertions.

The exact Commands case `cmd_directory_cache_invalidation_during_enumeration_is_retained`
is also eligible for no-activation execution because it exercises the directory
cache cancellation boundary using an owned sandbox, synthetic pipe I/O and worker
threads; it does not send physical input or require a foreground window. This
exception requires that exact case filter with both flaky and order proof injections
empty. Prefixes, case variants, combined filters and proof-injected runs retain the
ordinary Commands warning, window isolation and interactive desktop classification.

The exact Commands case `folderView_drop_integrity_guards` has the same admission rule.
It submits synthetic drop data, key flags and owned client coordinates to the real
FolderView drop handler in the marked sandbox. The UI thread's no-activation guard
stays active through task and pane cleanup. Physical drag and input acceptance
remain in the interactive suite.

On a registered Windows SMB share with exact binding, `FileOps_SmbExactRenameProvider` also verifies the host File Operations admission for a Batch Rename to a new name and a Change Case of the same file. It requires the exact completion receipt and spelling, unchanged content and an untouched unrelated destination. `FileOps.Smb.SharedRenameTaskUs` records admission through completion for each origin. The case uses its existing owned fixture. When the provider opens the file and establishes that exact identity is unavailable, both scheduled origins must return a failed, not-attempted receipt and preserve the source spelling, bytes and unrelated sibling. The case records both refusal timings before reporting the exact-binding checks as skipped. The owned Windows SMB control exercises this path with test-only identity suppression. Live Samba runs use the provider's actual capabilities.

The loopback Beeline Move fixture expects a native rename without interaction. An unexpected
actionable decision fails immediately with the task ID, conflict bucket and HRESULT.
The test records the cross-root Copy as having no terminal result when the transfer
stops before completion. A Phase 10 metadata timeout identifies the current step.

The same exact-binding case uses the Local provider's destination-scoped information-class failure hook for three live legacy no-replace controls. The fixture checks the hook fired and verifies an occupied name preserves both files, a free-name Rename preserves identity and bytes, and a case-only Rename publishes the exact requested spelling. An endpoint with a proved absence of exact binding qualifies only for the existing refusal result.

On the exact route, the same case pauses a scheduled Batch Rename before provider mutation and requests cancellation. The task must report `ERROR_CANCELLED` with no publication, preserve the source and unrelated sibling, and leave the new name absent. `FileOps.Smb.SharedRenameCancelUs` measures the interval from the cancellation request to the completion event.

Remote scheduled Rename witnesses use a private `FolderWindow` and engine for their completion receipts. The remaining
Win32 audit classifies the owned parent by source path, the `Owned remote Rename test` title, the hidden `WS_POPUP`
style and the fixed fixture geometry. The test uses the activation blocker and retires its private tasks on exit.

The exact Commands case `main_menu_information_architecture` runs with the process-lifetime no-activation guard. It changes panes programmatically and sends `WM_INITMENUPOPUP` to the owned main window. It verifies that Files offers Batch Rename and Change Case for the Local provider and disables both for the Dummy provider. It invokes Batch Rename on Dummy to verify the non-blocking refusal, restores the pane and records `fileops.rename.files_menu_availability_us` for each menu refresh.

The non-activating File Operations case `FileOps_DeferredExitRefusesNewWork` also checks Create Folder against a delayed Dummy provider. It waits on the exact second Create Folder task before mutation, navigates the pane to a sibling, then verifies that completion preserves the new pane path and creates the directory only under the original parent. `FileOps.SelfTest.CreateFolderAfterNavigationUs` records release-to-completion time and name-prompt latency.

The exact Commands case `cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation` injects publication failure for the stored ZIP and 7z writers. Each attempt preserves the previous output bytes and retires only its staged sibling by handle. It also holds each Pack worker just before commit, verifies that the command has returned to the pane, and cancels the task while the previous archive remains readable. The worker reports exact rollback and a later attempt publishes a complete archive. The exact regular-file cleanup control also verifies that the published archive denies a competing write open while source revalidation is held. For directory cleanup, this case approves a mixed directory and file selection with a nested file and empty directory. It reads the resulting ZIP and 7z payload through the archive provider after source removal. It checks Cancel with a prior output and verifies that adding a child, rewriting a same-size file or changing the bound ancestor identity before preflight preserves the complete source set. The ancestor case attempts a real swap first and uses the Local provider's test identity namespace if Windows refuses the swap while source handles are open. A forced identity refusal and an omitted link exercise retention without consent. If Windows lacks symbolic-link support or privilege, use a sandboxed junction. Require the link, its directly checked referent and the original files to survive, with neither the link nor its descendants in the ZIP. A sandbox refusal fails the fixture. The case also holds a competing writer across exact cleanup consent for both Pack formats and checks that both files are preserved. Its Local reader witness verifies that a second writer is denied during a versioned read and that the old binding refuses a same-size change. The Pack source guard checks the worker publication result and retained archive handle at cleanup admission. The identity-less Delete witness awaits the real parallel Pack result through an alternate path spelling while the earlier Delete still waits, then verifies that the changed tree is refused and the archive survives. The Unpack controls hold the stored and deflated ZIP workers before committing an entry. Cancel preserves the ZIP and the prior output, rolls back the private stage and queues no source cleanup even after cleanup consent.
The case has the same
admission rule. It dispatches real archive commands on sandbox fixtures through synthetic
input and answers the archive cleanup question within the test. The case verifies that an
Unpack collision skip preserves the selected archive and its existing destination, and that
Pack keeps the originals when a link is omitted from the archive. The stored ZIP and 7z controls each publish a complete
selection with nonempty and empty directories while keeping the original files and folders. Delete after queues no Delete
and asks no cleanup question when this selection lacks exact descendant authority.

The exact Commands case `cmd_pane_batchRename_admission_worker_owned_cancellable` uses the same
no-activation admission. It opens Batch Rename on the guarded UI thread, starts its worker through
an owned test hook and posts a close message to the window. It verifies worker admission, cancellation and
teardown using owned provider fixtures.

The exact `cmd_pane_changeCase_task_payload_truth` Commands case also admits `-NonInteractive`.
It posts tokenized updates to the test-owned window and checks the task receipt and completed card.

Before opening any fixture, bind `LOCALAPPDATA`, `TEMP` and `TMP` to marked
capture scratch through the canonical `ScopedEnvironmentVariable` helper. Refuse
capture if that isolation fails, and restore all original environment states.

The expanded case has 45 scenes: the original 26, eleven utility-dialog/shortcut
scenes, three Terminal scenes and five provider scenes. Modal utilities MUST cancel
without applying, launching editors, changing attributes, writing lists or creating
archives/shares. Shared Directories MUST use its injected synthetic provider and
never enumerate or manage Windows shares. Local-only option forms use a UI-thread-only presentation entry point guarded by
the no-activation blocker; they make no provider calls and admit no actions.
Modal captures use the owner UI thread and posted cancellation, with no worker
join or synchronous cross-thread destruction.

Create Directory and New File static scenes use the same guarded
DebugShowDocumentationUtilityOptions presentation entry point as the other local-only
option forms. Require cancellation without admitting an action. Their ordinary pane-command
focus restoration remains covered by the interactive Commands cases; the static scene retains
the complete process-owned foreground witness through prompt teardown.
New File supplies an empty actual target folder and a separate invented display path, so
name validation cannot inspect that displayed filesystem location.

Terminal documentation MUST use a per-thread, one-instance factory arm, consumed
with `exchange(false)` and cleared on scope exit. It renders fixed VT bytes through
the real engine and native embedded/floating hosts without opening a shell, PTY,
profile, history file or displayed path. A second ordinary instance MUST prove the
arm did not leak. Before reading documentation exports, the fixture MUST obtain an
ordinary unopened Terminal owner through the normal enabled factory and retain it
through all export calls; a deferred catalog placeholder is not a loaded module.
These frames qualify Terminal presentation, not shell execution.
The native fixture also verifies the loaded Find hint preserves both U+2022
separators; its UTF-8 resource source declares code page 65001.

FTP, Google Drive, OneDrive and S3 browse their production providers against the existing
owned loopback fake APIs; MTP uses its fake in-memory backend. Seed only invented
objects. Capture readiness MUST prove named rows arrived. Destroy each workspace,
release its provider/interfaces, then stop the endpoint before unpinning its module.
Real account/credential/device resolution is forbidden. The invented Drive aliases
are accepted only while the existing fake-mode guard is active.
Workspace fixtures MUST use canonical provider-qualified navigation and assert
that the injected fake instance remains bound. An FTP authority must not become
a Windows UNC navigation.
The fixture MUST pin the catalog configuration to the same owned fake settings
before navigation, because navigation reapplies that configuration to injected
instances. Restore it before endpoint shutdown. Direct enumeration, named rows,
the injected instance identity and the visible top child MUST all be witnessed;
the earlier workspace must be hidden so a populated but occluded provider cannot
qualify a screenshot.
MTP's documentation library MUST be pre-seeded directly in its existing RAM fake
backend and remain read-only. Warm the virtual-root menu and invented phone
listing directly: the native journal-probe counter may advance by at most one
absence check per identity in the empty isolated profile. It MUST then remain
unchanged through browsing/capture. Position the pane through RAM before injecting
MTP so repinning cannot query an unrelated previous provider path. Uploads and
recovery-journal mutation are outside this scenario; the existing MTP absence-cache
contract applies.

`ViewerPETests TestViewerVlcDocumentationPlayback --no-activate` generates a silent
AVI in the marked sandbox and uses an installed, explicitly pinned VLC runtime.
The generated 12-second clip has 60 frames at 5 fps. The fixture identifies its
software decoding and `wingdi` output; it does not qualify every GPU output mode.
Its joined MTA capture worker reuses the canonical whole-frame probe while the
owner UI keeps pumping libVLC resize/presentation messages. Client-region negative
controls deliberately call that worker and MUST retain owner-thread rejection.
The owner UI MUST prepare `ScopedWindowScreenshotAdmission` before starting the
worker and restore the borrowed APPWINDOW bit after it retires; NOACTIVATE remains
intact. A worker MUST NOT change another thread's window styles. The original
20-second success deadline remains unchanged. Timeout cleanup MUST keep pumping
for at most five additional seconds before joining; late completion remains a
timeout failure. A worker still running after cleanup terminates the owned child
for parent-harness containment. An event-gated negative control releases a worker
only after its deadline, requires a synchronous owner-window message to complete
during cleanup, and proves wrong-thread admission rejection and style preservation.
Publication requires a real player/video child, positive decoder time and duration,
whole-frame generated-video color populations, and stable decoder time after the
owned video child's native pause action. The asynchronous HUD sample settles
before a separate stability interval. Negative controls MUST reject client-region
probes from the wrong UI thread and a whole-frame color absent from the video.
Do not substitute debug
playback-state injection or a missing-runtime frame. Retain runtime/media hashes,
observations and complete unedited captures. A host without VLC records the missing
prerequisite; its skip cannot qualify or publish playback illustrations.

`ViewerPETests TestViewerDocumentationGallery --no-activate` renders generated
text, image, PE, HTML, JSON, Markdown and unavailable-runtime VLC fixtures through
the actual viewers. Virtual display names map to generated backing data inside
the marked sandbox. VLC consumes its generated Wave through the local-file route;
its installation-error capture MUST show only the invented leaf name and MUST NOT
expose the sandbox path. It MUST keep runtime autodetection disabled and prove the
installation error offers the download action, rather than a file-access error.
`TestViewerSpaceLifecycleCaptures --no-activate` renders the synthetic scan,
refresh, empty/error and Explorer/Analyst states. Its fixture-owned ViewerSpace
window filters `WM_MOUSEMOVE` and clears any earlier hover before capture. An
owned tile mouse move checks this isolation while directed selection clicks
and F5 remain active. The completion timer must still settle and record the
successfully presented Done bitmap through the ordinary renderer. Publication
MUST retain complete frames, scenario/DPI/build provenance and whole-frame privacy review. A rendered
VLC unavailable-runtime example MUST be labelled as such, never as playback proof.
Focused presentation evidence does not qualify real input, hardware, network
providers, storage performance or Full validation.

## Overview

RedSalamander ships three debug self-test suites:
- `--compare-selftest`
- `--commands-selftest`
- `--fileops-selftest`

This document defines the normative result contract shared by those suites.

`local_search_index_status_snapshot_does_not_wait_for_warmup` holds an owned
initializing-progress gate while the repository's volume mutex is held. An
optional in-memory status snapshot must return unavailable within 500 ms while
that gate remains closed, without publishing partial counts. The fixture then
releases, cancels and joins the seed worker; it never enumerates the volume MFT.
The ordinary service startup/query cases retain their default seed strategy and
their existing deadlines. A traversal-only diagnostic control cannot qualify them.

New Compare cases also belong in the native runner's explicit case list; a correct
native payload does not excuse a coverage-invalid wrapper result. The interrupted-Move
breadcrumb fixture assigns a fresh nonzero synthetic clipboard sequence per repetition,
preserving consumed-sequence rejection. Its existing three-second readiness budget
observes the first terminal paint and expands any actual compact card before applying
the unchanged visible-action, exact acknowledgment and untouched-source assertions.

FileOperations qualification runs through `Tools/Run-AllTests.ps1`. Each contained
FileOperations process, including an isolated or shuffled classification retry,
gets a fresh `LOCALAPPDATA` directory under the current run's scratch root. Fake MTP
recovery journals must not reuse or mutate the caller's profile. Keep that directory
stable until the contained child exits, because a provider worker may outlive an
individual case. The runner never changes the parent's environment. A direct native
diagnostic must supply the same isolated local-data setup; it is not Full evidence.

Terminal Facts and localized completed-results cases use private File Operations
state and the production popup projection. The Issues diagnostic producer case
owns the diagnostic ring, completed rows and private Issues pane it exercises.
Real completion publishes and prunes the fixture's own history. Each fixture
preserves the application's existing windows and prior cases' rows. The
secondary-owner completion checks exact foreground identity. The stable
hosted-tree case also checks native focus. A mismatch records the before and
after foreground window, process and thread, plus native focus where checked.

Every runner build mode enables `RSBuildEnableTests=true`, including focused
Release All/Compare/Commands/FileOps; Full also retains its embedded compiler
debug-information override. Any planned in-product selftest requires both the
test-enabled build receipt and the actual executable's ENABLE_TESTS resource
marker before desktop admission or launch. A test-disabled or malformed image
fails with blocked attestation, also with SkipBuild. Production packaging still
requires test-disabled artifacts under its separate contract.

Identity-less Delete fixtures that inspect technical Information diagnostics own a
bounded in-memory diagnostic budget of at least 65,536 entries for their case scope.
They preserve a larger configured budget, remove only their owned task diagnostics
at the worker quiet point, and restore the original optional setting on every exit.
The ordinary 256-entry UI reservoir may correctly evict technical notes before
actionable rows; absence from that cache alone cannot prove missing audit logging.
Retention-pressure fixtures continue to exercise the production limit explicitly.

Popup idle-cadence traces attribute each real-popup task-snapshot call to its
source line at the exact tested revision. Test-enabled builds maintain a bounded
16-site UI-thread counter table with an explicit unattributed overflow counter;
observing it never builds a snapshot, paints or calls taskbar COM. Production
builds retain their original state and call signature. The cadence fixture logs
per-interval deltas so excess snapshots can be traced to the actual caller while
all existing timer, snapshot, heartbeat and copy/scan budgets remain unchanged.

Native environment helpers distinguish a missing variable from a present empty value,
including Windows' one-character required buffer followed by a zero-character successful
read. Scope restoration preserves both states exactly. Actual read errors and buffer-size
races remain failures; an optional measurement override cannot default after a read error.
ProductUiTests exercises missing, nonempty, empty and nested empty-value restoration.

The floating Terminal restore fixture waits for the asynchronously restored snapshot's
exact tab IDs, order, duplicate paths and active index before closing any restored tab.
It uses the shared bounded snapshot wait, reports the observed state on timeout, and
retires only its current-process/UI-thread root before borrowed local settings unwind.
One message-pump turn is not proof that a posted restore sequence is complete.
The synthetic ViewerVLC forced-parent fixture first proves loader work is drained and
no VLC player exists, then holds cleanup with its owned release event through caller
reference release. It retains the 250 ms parent-destroy return limit, reports the measured
time, proves immediate child destruction and dispatcher pinning, and releases the event
before requiring eventual unload. This does not qualify installed libVLC stop latency.

Provider-matrix fixtures keep large `FileOperationState::Task` instances in scoped
owned heap storage. Their bounded conflict histories must not accumulate in a single
Debug UI-thread stack frame; nested provider I/O and diagnostics need stack headroom.
Preserve each fixture's destruction scope and execute the complete provider matrix
after changes to this ownership. A child result file cannot establish parent coverage
when the parent crashes before publishing its final results.

Compare-only startup is headless only when its selected cases do not require host
services. `CompareDirectoriesSelfTest::RequiresHostServices` applies the same
declared-case filter semantics as `ListCases`: saved-profile remote cases (except
UNC-only SMB), remote FTP fallback search, credential storage/Hello cases and
cloud connection-configuration gates use the existing application/FolderWindow
host. They retain `--selftest-no-activate` and the ordinary owned host teardown;
this is not authorization to bypass credential, TLS, SSH, or Hello policy.
`host_services_startup_selection` tests exact, prefix, comma-set, case-insensitive,
unknown and pure/headless selections; `host_services_startup_context` requires a
unique missing-profile metadata lookup to reach `ERROR_NOT_FOUND`, with no secret
or network access. Missing host context in configured remote credential checks
and selected credential/cloud-gate cases is a test failure, not an
environment/capability skip; the selection case also tests this classification.

Related documents:
- `Specs/Testing/Testing_TestCoverage.md` — coverage policy and required risk map
- `Specs/Testing/Testing_SelfTestRemoteCredentials.md`
- `Specs/Testing/Testing_PerformanceValidation.md`
- [Curated run evidence](../../Measurements/TestRuns/README.md) and [historical archive](../TestRuns/README.md)
- `Tests/README.md` — central test infrastructure index
- `Tools/Run-AllTests.ps1` — unified test runner with summary reporting

`--fileops-selftest` must cover the verification setting-to-confirmation snapshot chain, Preserve/Skip
link handling and semantic tree-Move retargeting, destination containment, name/limit feasibility,
capability-v2 provider truth, identity replacement races, publication/delete uncertainty,
Recycle escalation, clipboard consumption on admission, discovery Skip/non-starvation, and
cancellation at bind/read/write/verify/delete boundaries. `FollowTargets` cases are retired and must
not be registered under a new name.

Capability-v2 contract tests must reject an empty document, a missing required operation member, or
a non-boolean operation member. Every complete provider document contains both `operations.move`
and `operations.nativeMove`: `move` admits the provider Move entry point for the queried path/profile,
while `nativeMove` independently proves the qualified native strategy. Provider-matrix tests must
exercise them independently so a legacy Move bit cannot silently become native-strategy authority.
The same matrix must exercise the pure Move selector: Native wins without querying Copy; a proven
Copy pair plus Move pair, exact bound/conditional Delete, exclusive/conditional publication, and
both binding interfaces selects Managed; a missing destructive fact selects Copy-only; and a
missing Copy pair rejects. Executable Local cases cover exact regular-file and nested-directory
Managed cleanup plus a pre-existing external writer that forces a successful Copy-only/source-kept
downgrade before source deletion can be armed. Source-contract tests require the bridge to receive
both qualified endpoints and the Managed-only cleanup permission. The cross-root native probe
uses those endpoint tuples to separate same-root proof from the native-device check.
The source contracts bind the shared owned-file race injector to both the bridge directory
creation case and the Native Move file-collision case using their distinct path settings.
Every complete provider document also contains Boolean `operations.createDirectory` and positive
`names.maxComponentUtf16`. File Operations provider-matrix coverage queries the concrete parent and
candidate with `FILESYSTEM_CREATE_DIRECTORY`, proves Local and Dummy admission, rejects read-only
7-Zip, empty `rootId`, Local device/`GLOBALROOT` namespaces, and invalid provider-native component
separators, and verifies that only a qualified builtin Local candidate may use the Win32 fallback.
S3 debug contract coverage proves conditional zero-byte trailing-`/` marker creation plus
empty-prefix Copy/Move publication and source-marker cleanup; S3 Table remains non-advertised and
unsupported for Create Directory.
S3 multipart coverage also creates four simultaneous known-size 4-KiB writers and requires an
aggregate reserve no greater than 16 KiB. MTP fake-backend coverage includes
`mtp_public_writer_and_reader_memory_is_bounded`: a 12-MiB public write/read must use staged-file
publication, zero private payload buffering, at most 4 MiB for upload/relay, at most 8 MiB for
verification, and one reusable reader request state of at most 8 MiB. A failed ordinary seek must
not poison the reader; only a watchdog-abandoned device command may make it terminal.
The fake MTP delayed-reader watchdog cases create their readers with the ordinary setup timeout,
then verify and arm the 50 ms command timeout before the delayed read. Recovery uses the ordinary
timeout while stale readers must still fail immediately; delayed-read and unload checks remain intact.
Managed-cleanup cases also pause after destination publication and prove the retained Local binding
blocks a pathname rename/replacement, inject one known Sharing Violation and require the central
Retry action to reissue only conditional Delete, and inject an unknown mutation outcome that leaves
source plus destination, returns indeterminate, and creates no whole-item Retry prompt. Pure outcome
tests distinguish Removed, Retained, Indeterminate, and provider-contract contradiction.

## Trusted incremental validation

[`Operation Startrail`](../Plans/Done/Operation_Startrail_TrustedIncrementalValidationAndResumableFullEvidence_2026-08-13.md)
introduced trusted affected-test selection and resumable Full evidence. Fresh remains
the default and the mandatory CI/nightly/release/final-closeout path; explicit local
Resume and Affected have the narrower authority defined below.

Build evidence Phase 1 is active. `Run-AllTests.ps1 -SkipBuild` MUST reject path-only
reuse and require a schema-valid, test-enabled full-solution receipt for the exact source
snapshot, platform, and configuration. Before any test process launches, it MUST verify
the receipt pointer against its immutable content-addressed record, rehash every attested
output, and require every file-backed executable or plugin in the selected CI/Full plan
to be present in the declared runtime closure. The same verification runs after an
artifact-writer re-attestation. CI/nightly consumers MUST verify and locally rebind the producer's
same-workflow portable attestation after all staging and before invoking `-SkipBuild`.

A family filter, case filter, repeat/shuffle variant, or capability-reduced run is not a
Full closeout even if a legacy artifact or display label contains `Full`. A raw passing
entry, interrupted entry, provisional entry, or logical result from a changed monolithic
`RedSalamander.exe` is not independently reusable Full evidence.

Resume reuse requires an immutable promoted entry, a
matching post-entry workspace snapshot, a compatible artifact epoch and receipt, an
unchanged outcome/skip policy, and aggregate schema-v2 support in every consumer.
Artifact-mutating tests must declare their artifact read/write sets and may not silently
invalidate earlier evidence. Commands-family reuse after a changed monolithic executable
requires a proved independent logical artifact; otherwise the affected Commands surface
must run comprehensively before Full can be green.

`-Suite Full -ValidationMode Resume -ResumeFrom <origin>` reuses only exact-artifact
promoted evidence from that direct origin and executes every non-cacheable or mismatched
entry. `-Suite Full -ValidationMode Affected` executes only the governed affected set,
does not reuse results, and reports repository `NOT_EVALUATED`. Invalid combinations fail
before artifact locking/building. CI/nightly/release workflows explicitly pass Fresh.

### Stable validation-plan entries (Phase 2 active)

Every `Get-RSTestRunPlan` entry MUST have a stable lowercase semantic `Id` independent
of its display `Name`. Duplicate or missing IDs fail plan construction. The canonical
`validation-plan.json` binds the requested suite/mode/coverage scope and, for every
entry, kind, repository-relative executable/script and working directory, ordered
arguments, result contract, impact/input sets, artifact read/write/produced sets,
receipt invalidation scopes, cache policy, environment inputs, coverage/repeat/order
identity, outcome/skip policy, resource classes, duration key, and desktop requirement.
Display names are serialized for operators but excluded from `plan_digest`; every
behavior, coverage, resource, or policy field is included.

Fresh runner execution order and commands come from these same entry objects.
Quarantine repair projections MUST copy all entry metadata while changing only the
reviewed focused-case arguments. `ToolsPesterTests` excludes
`RequiresBuildToolchain`; Full runs those cases through the separate
`ToolsPesterBuildToolchain` entry, which declares profile artifact mutation and receipt
invalidation. The runner passes its selected platform/configuration through isolated
process environment inputs, and the deployment test must delete, build, lock, and inspect
only that exact profile. Its contained targeted compiler operation has a 60-minute guard,
independent of product performance budgets. No hidden build-toolchain Pester case may
execute inside a read-only entry, and no Release or ARM64 plan may silently mutate x64 Debug.

### Workspace barriers and entry fingerprints (Phase 3 active)

Before launching a test, the runner MUST publish a stable initial workspace snapshot
and one schema-valid fingerprint for every planned entry. It MUST acquire and publish a
post-entry snapshot after every normal entry and quarantine repair, plus a final
snapshot. A mismatch from the initial snapshot is a blocking source mutation even when
the test itself passed. Runner evidence under `.build`, archived evidence under
`Measurements/TestRuns`, `Specs/TestRuns`, Git metadata, and logs are excluded to prevent self-invalidation;
ordinary untracked source and tooling files remain included.

Each fingerprint MUST bind the plan/entry semantics, workspace and input identities,
verified build receipt/runtime closure, current artifact epoch, reviewed runner/schema
dependencies, classification and outcome policy, quarantine state, and every declared
non-secret capability input. Unknown declared environment inputs fail planning. Fresh
still executes every entry; a fingerprint match authorizes reuse only through the
explicit Resume promotion/receipt verification path.

### Impact explanation and Affected mode

`-ExplainPlan` MUST construct the same stable suite plan, acquire the canonical workspace
snapshot, validate the governed build/import/runtime graph, and publish the deterministic
affected-set decision without acquiring the artifact-operation lock, building, or
launching a validation entry. An optional `-ImpactBase` resolves locally through
merge-base and never fetches. Normal Fresh runs publish a shadow decision after their
fingerprints and still execute all entries. Affected derives its filtered execution plan
from that complete Full decision and cannot report repository health. The console and JSON MUST distinguish
affected from unchanged entries and state `advisory_build_action` without suggesting
that unchanged means reusable. That field explains impact scope only; it does not dispatch,
suppress, or reorder the runner's independently governed build phase.

### Resumability checkpoints and exact reuse

CI and Full Fresh execution MUST persist the plan/decision and checkpoint each stable
entry before launch. A passing entry remains provisional until terminal artifacts are
preserved and its post-source/receipt/epoch barrier publishes an immutable promotion.
The aggregate run is passed only when all required entries are promoted and no source,
quarantine, or runner failure remains. Interruption leaves inspectable state. A later
explicit Resume may reuse only entries that already reached immutable promoted state and
still satisfy every exact identity.

The artifact-mutating Tools Pester lane MUST be first in the canonical Full plan and use
PowerShell 7. Before launch, `Run-AllTests.ps1` MUST verify the current epoch barrier,
suspend the selected receipt pointer, persist a `mutating` epoch, and invalidate every
intersecting promotion. Before suspension, the runner MUST validate the pre-mutation receipt's
single positive Windows build number, pass it as scoped `RS_VALIDATION_BUILD_NUMBER`,
and restore the caller's environment. The deployment writer MUST pass that exact number to its
targeted build and check the resulting receipt, even when a CI run number differs.
Artifact readers MUST reject mutating, interrupted, epoch-mismatched,
or receipt-mismatched state. After the writer completes, the runner MUST rebuild/re-attest
the same full-solution profile, byte-verify that receipt, publish a create-only
content-addressed epoch decision, atomically switch run state back to `stable`, and
recompute the impact decision and every downstream entry fingerprint before any artifact
reader starts. Re-attestation MUST preserve the originally verified dependency recipe.
Before suspension, reopen any original SDK descriptor and close its reader; pass that
descriptor to the rebuild and require unchanged recipe/key/manifest/descriptor hash
before downstream native execution. Refuse lost or changed SDK input rather than
silently switching an SDK runtime qualification to Source.
A crash after suspension remains receipt-less and repairs to interrupted;
it cannot expose earlier evidence as current. Rebuilt MSVC binaries and PDBs are not
required to reproduce the pre-entry byte
identity. Re-attestation MUST apply the same suite-owned build environment as the initial
build, including `RSBuildEnableTests=true` for Full, even when the run entered through
`-SkipBuild`; a byte-valid receipt for a production-only Monitor binary is not compatible
with the Full executable selftest plan. Full's initial build and post-writer
full-profile re-attestation MUST use embedded compiler debug information while retaining
final linker PDB output. This avoids the process-global MSVC compiler-PDB service during
a promoted full Rebuild, so disjoint worktrees remain concurrent without C2471
contention. Ordinary `build.ps1` and CI builds retain ProgramDatabase by default. The
MSVC 14.51 `/Z7` + `/MP` internal-compiler failure for
`Common/SearchTextHelpers.cpp` is contained by compiling only that translation unit
without `/MP`; the Full profile keeps project and remaining compilation parallelism. The
runner MUST restore the caller's process
environment after the scoped re-attestation. The writer uses `ExactArtifact`: an exact Resume may reuse its promoted
post-entry receipt/epoch evidence, but if the writer executes again all earlier reuse
decisions are conservatively replaced with current-epoch execution decisions. General
non-isolated writers likewise increment the artifact epoch and invalidate intersecting
earlier promotions.

Nested `build.ps1` and in-process Pester boundaries may alter PowerShell's loaded-module
scope. `Run-AllTests.ps1` MUST re-import its Startrail fingerprint, impact, evidence, and
build-evidence command surface after each such boundary before snapshotting, re-attesting,
or publishing evidence. Shared evidence modules MUST NOT force-reload a dependency they
do not own, because removing that dependency can also remove commands imported by the
runner. Focused source-contract tests guard both sides of this boundary.
Run fixtures that import a copied repository module tree in a contained child process. This preserves the canonical
module owners for later in-process Pester cases.

## Result Contract

Source guards for clipboard admission must tolerate formatting whitespace while preserving
the accepted-admission barrier and prohibition on terminal-success consumption. Their native
counterparts remain required. Shared File Operations traversal policy source witnesses must
ignore formatting whitespace, retain every quantitative ceiling and shared reservation-function
and consumer assertion, and reject semantic substitutions. Copy presentation fixtures must declare complete-size and logical
child-count availability explicitly: a positive listed size does not establish a complete total,
and selected-root item counts must not substitute for unavailable copied-child counts. Localized
written-byte fallback and supported child-count presentations retain separate assertions.

### Case coverage

Every declared self-test case must produce exactly one case result in the suite `results.json` during
normal single-pass execution. When `--selftest-repeat=N` is supplied, each matched case must produce
one result per requested repeat attempt and each repeated result must include a one-based
`repeat_index`.

Allowed statuses are:
- `passed`
- `failed`
- `skipped`
- `crashed`

There must be no declared case with a missing status.

### Skip semantics

- `skipped` is the correct result when a declared case cannot run because a required precondition is absent.
- Every skipped case must carry a human-readable reason.
- Every skipped JSON row must carry `skip_class`. The shared emitter classifies ordinary
  reviewed precondition skips as `declared-capability`, list-only rows as
  `static-declaration`, and runner backfill/early-stop rows as `unexpected`.
- Skipping is part of normal suite behavior only when the entry's `outcome_contract`
  explicitly allows the case or its skip class. All-skipped, unclassified, forbidden,
  or otherwise unallowed skip sets fail the normalized terminal result.

### Setup failure behavior

If a suite encounters a fatal setup failure before all declared cases can run:
- the setup failure itself must be recorded explicitly,
- unreached declared cases must still be emitted as `skipped`,
- each backfilled skipped case must explain that it was not executed because of suite setup failure.

### Select standalone interactive viewer entries

`Run-AllTests.ps1 -Suite CI -ValidationMode Fresh -SkipBuild -ViewerDesktopEntryId <ids>` can
select `viewer-pe.interactive`, `viewer-sqlite.interactive`, `viewer-pe.find-prompt` and
`viewer-pe.goto-prompt` by exact case-sensitive ID. The four standalone entries have no preceding
artifact writers. Use an exact test-enabled solution receipt on the native host architecture.
Execute the entries in canonical CI order with their existing native commands, resource classes,
desktop lease, warning and teardown. The person at the desktop agrees to the window.
`-ExplainPlan` prints the selection without entering the desktop lease.

## Conditional Coverage Rules

Conditional coverage must remain part of the suite membership. Preconditions change execution status, not case existence.

Examples:
- remote smoke tests skip when required connection profiles, secrets, or sandbox roots are absent,
- plugin-dependent tests skip when the plugin is not available,
- machine-dependent filesystem coverage such as ReFS skips when the required volume is not present.
- self-tests that run before the normal application window exists may skip host-owned connection UI paths only when the host returns `HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE)`; other secret, profile, and plugin-configuration HRESULTs remain real failures unless they are an explicitly documented precondition.

A case must not disappear from the suite just because the current machine lacks its prerequisites.

Environment variables may select alternate test inputs such as profile names, but they must not be used to remove a declared case from suite membership.

## Suite and Aggregated Results

- Suite `results.json` files must preserve per-case status and reason.
  File Operations capability/admission failures retain the observed parse, decision, rejection and
  provider-call counts, measured total and component times, and unchanged profile ceiling in that
  reason. Safety-contract aggregate failures name each failed sub-witness and count checks not
  executed after a retained failure; a trace-only reference is insufficient to diagnose hosted results.
- Aggregated self-test results must count `passed`, `failed`, and `skipped` consistently with the suite artifacts.
- The runner must select an aggregate suite by exact suite name; the mere presence of a
  `cases` property in another suite is never a match. It must reconcile declared counts
  against case rows and reject missing/malformed JSON, no cases, wrong-suite results,
  invalid statuses, aggregate mismatch, or incomplete/all-skipped outcomes.
- Pester success requires a PassThru result with nonzero discovery, at least one pass,
  zero failures/pending/inconclusive results, and only explicitly allowed skips.
- Every entry kind must pass through `ValidationTerminalResult.schema.json`; evidence
  promotion binds that terminal-result digest and cannot infer success from process exit
  code, failure count, and classification alone.
- In-product self-test suites must use the shared result-emission helper for suite-level case insertion, status counts, and first-failure propagation. Suites may keep distinct execution models, such as `SelfTest::RunCase` or FileOperations phase-state execution, but summary emission must stay centralized.
- In-product self-test suites must flush suite `results.json` through the shared case-result emission path after every recorded case. A crash or timeout must not erase the identities and statuses of earlier completed cases.
- The unified runner must compare each executed in-product suite's result names with runner-native `--selftest-list-cases` output for the same suite/filter and fail on duplicate expected names, duplicate actual names, missing declared results, or unexpected extra results. When `--selftest-repeat=N` is active, duplicate actual names are valid only when every expected repeated case appears exactly `N` times. CompareDirectories may emit an extra `setup` result for explicit setup failure reporting.
- `Tools/Modules/Testing/TestInventory.psm1` is the source-derived manifest for static Commands
  registrations, Compare registrations, FileOperations active phases, Tools
  Pester files, native `Tests/*.vcxproj` surfaces, and canonical CI/Full run-plan
  entries with execution kinds. Native project names must have set equality with
  project-backed run-plan surfaces; `PerformanceTests2` is `CppUnitTest`, other
  native test projects are `Executable`, and script/self-test surfaces retain
  their declared kinds. `Tests/README.md` and `Testing_TestCoverage.md` describe
  coverage but must not own mutable current totals. Use
  `Tools/Get-TestInventory.ps1 -Format Json` and runner-native
  `--selftest-list-cases` output for live inventory instead of copying counts
  into documentation or Pester expectations.
- `Tools/TerminalEngine/HistoricalTerminalProfiles.json` seals the exact Gate0/Round4
  test bytes and identities. Current Terminal runtime upgrades must add or update
  assertions only in its `currentRuntimeTests` cohort; they must never edit a
  `historicalTests` file or its expected hash to reflect the active runtime.
- When `Tools/Run-AllTests.ps1` is invoked with a non-empty `-CaseFilter`, runner-native case listing must return at least one expected case for each executed self-test suite. A zero-expected, zero-actual filtered run is invalid evidence and must fail as result coverage drift.
- Runner-injected coverage failures must contribute to the effective suite status, displayed failure counts, runner aggregate `exit_code`, and process exit code even when the native self-test process exits successfully.
- Runner exits are typed: 0 PASSED, 1 FAILED, 2 NOT_EVALUATED, 3 invalid CLI/plan,
  4 blocked/missing attestation, and 5 corrupt evidence. Explain and Affected return 2,
  which CI/release consumers must reject as a completed repository gate.
- Checked-in archived runs may contain skipped cases; that is valid when the skip reason documents the missing precondition.
- Failed Pester cases preserve bounded assertion and stack details in their case reason,
  and the Pester entry failure reason retains up to four named case details. Large
  assertion payloads are truncated with an explicit marker.
- `Tools/Run-AllTests.ps1` must tolerate both direct suite JSON (`commands_results.json`, `compare_results.json`, `fileops_results.json`) and aggregated run JSON (`selftest_run_results.json`) when summarizing archived results.
- Immediately after each contained native self-test exits, the runner writes a unique create-only
  `artifacts/native-process-exits/<guid>.json` with its PID, executable path, UTC observation and signed
  process exit code. Keep it outside the rotating `selftest/last_run` tree and separate from the
  normalized suite verdict: missing or stale case results can fail coverage even after a zero native
  exit. Classification retries create independent records. A write failure fails the runner;
  archive refusal retains the original record with the failed run.
- After the original Commands child returns a negative native exit and containment closes, the
  runner may emit `[selftest-commands-crash]` to the console before desktop retirement and archive
  processing. The record links the native launch ID and signed exit to the last observed case entry
  or return. The runner observes the current run's guarded Commands trace path before launch.
  A new file or a change in its length, creation time, or write time permits a bounded read after
  containment closes. This compares the two file observations directly, so coarse filesystem
  timestamps can precede the launch clock. The runner reads at most 64 KiB and publishes only a
  complete case boundary with a bounded identifier. Missing, unchanged, unreadable or unsafe
  traces may omit the record. Use the existing verdict handling and corroborate any callback
  attribution with the corresponding crash evidence.
- `Tools/Run-AllTests.ps1` must also write a runner-owned `run-all-tests-results.json` artifact for every invocation. Multi-suite runs must preserve each suite's status counts, case names, failure reasons, skipped reasons, wrapper exit code, canonical `test_root`, and per-run `run_id` in that aggregate file so later suites cannot overwrite earlier evidence. The aggregate must also preserve a non-blocking `test_sandbox_audit` object that records the selected root, allowed run ids, unexpected sibling run directories, and unexpected direct children. Normal execution audits only the selected root and must not enumerate or mutate legacy locations outside it.
- `Tools/Run-AllTests.ps1` must also derive `run-all-tests-case-history.jsonl` and `run-all-tests-dashboard.md` from the aggregate summary. History rows must include `harness`, `case`, `duration_ms`, `status`, `reason`, `classification`, `seed`, `attempt`, and whether the row came from native case output or retry/shuffle evidence.
- Runner aggregate summaries must preserve blocking classification metadata: per-suite `classification`, `classification_reason`, `retry_attempts`, and top-level `classifications` counts for `flaky`, `regression`, `isolation_suspect`, and `unclassified_failure`.
- `Tools/Run-AllTests.ps1` must use exact `X:\RedSalamander.Perf` as `REDSALAMANDER_TEST_ROOT`, where `X:` is any selected fixed local drive. The default `X:` is the repository drive; `-TestRoot` or `REDSALAMANDER_TEST_ROOT` may select another fixed local drive but may not change the directory name or select a descendant. First creation requires `-AllowExternalTestRoot`, an existing non-empty unmarked directory must never be adopted, and later use requires the exact `.red-salamander-test-root` marker. Arbitrary absolute paths, drive roots, UNC roots, repository-local `.build\TestSandbox`, reparse-point components, alternate-data-stream syntax, and historical `RSPerf` names are unauthorized.
- All local test-generated scratch, process temp, logs, compact archives, dashboards, and validation evidence must stay beneath `X:\RedSalamander.Perf`. The root may contain only its ownership marker plus `runs`, `config`, and `evidence`; one invocation lives under `runs\<runId>`, and Startrail evidence lives under `evidence`. Build products and source fixtures may be read from the repository, but test execution must not write there. Promotion into checked-in `Specs\TestRuns` is a separate explicit review action, never an in-product self-test side effect. Pester tests that launch build subprocesses must allocate their captured stdout/stderr under the current run scratch with `New-RSTestSandboxScratchDirectory` when the tagged test executes; excluded-tag discovery must not create scratch.
- A disk audit validates the exact fixed-drive root and its current ownership marker before reporting any result, including when the requested root or its `runs` directory is absent. A missing or unauthorized root must fail closed rather than produce `is_clean: true`.
- The runner sets `REDSALAMANDER_TEST_RUN_ID`, redirects process `TEMP` and `TMP` into the current run scratch tree, clears inherited `REDSALAMANDER_SELFTEST_ROOT`, and restores every caller environment value on exit. Native helpers write their existing `last_run` tree under `runs\<runId>\artifacts\selftest\last_run`. Invalid root configuration fails closed and must never fall through to `%LOCALAPPDATA%`, process temp, or repository-local scratch. Direct harness launches derive the same drive-root location and require its marker.
- Native self-test scratch files must be acquired through `SelfTest::AcquireTestSandbox(...)`. The helper writes under `REDSALAMANDER_TEST_ROOT\runs\<runId>\scratch\<suite>\<case>\`, separate from `artifacts\selftest\last_run`; a marked direct launch uses `runs\adhoc-<pid>` beneath the same root. Commands plugin-config, viewer perf/close, BatchRename, ShellCommands, and Compare dummy fixtures use this helper instead of fixed drive-root, repository, LocalAppData, or process-temp paths. Nested test processes must remain beneath the current run scratch tree and must not create transient direct children of the root.
- Standalone harnesses must consume `REDSALAMANDER_TEST_ROOT` and `REDSALAMANDER_TEST_RUN_ID` and use the same `runs\<runId>\scratch\<harness>\<case>` layout. Direct launches derive exact `X:\RedSalamander.Perf` from the checkout drive and fail closed when its marker is absent; `.build\TestSandbox` is not a fallback. DxUi generated artifacts remain beneath the current run `artifacts\dxui`, and caller-selected output parameters must also pass the selected-root containment check before a test writes them.
- Runner preflight recognizes canonical IDs (`<UTC>-<pid>-<guid>`), standalone IDs (`<harness>-<pid>-<tick>`) and native `adhoc-<pid>` IDs. It archives abandoned parseable runs instead of deleting them, rechecking real owner liveness and process-start/PID-reuse metadata before mutation. Current/allowed/live-owner and unparseable manual directories remain protected. The disk audit retains that classification and reports blocked stale or unexpected directories without exemptions. Process-start lookup retains the Windows metadata fallback for protected processes. Explicit `Clean-TestSandbox.ps1` deletion remains a separate operator action with its original no-follow and VHDX checks.
- After contained children exit and the existing owned-VHDX teardown finishes, the runner renames its complete run to `evidence\completed-runs\<runId>` on the same marked volume. Passed, failed, skipped and early-exit output is retained, including scratch witnesses and hidden/read-only files. There is no payload copy, automatic deletion, overwrite, hard-link rewrite, or read-only clearing. An explicitly enabled alternate-volume run archives only its same-id participating marked roots as well; ordinary runs never inspect other drives. Existing run IDs are not reused.
- Archive transactions serialize per root/run through an exclusive file lease in `evidence\run-archive-records\<runId>`. Create-only flushed intent/completion records bind source and destination, disposition, relative membership, ordinary file/stream SHA-256, security, attributes, creation/write times and link targets. No-follow pre/post inventory verification is required. Only self-contained relative links may move unchanged; absolute/escaping links, mounts and unknown reparse points retain the tree for review. Disk preflight is read-only: only schema/path-validated detached receipts with an independently unattached image may archive; it never invokes cleanup to make a run eligible. A crash before or after rename is recoverable from the unchanged intent; changed bytes or destination collisions fail closed. No archive failure may produce a successful runner exit.
- Automatic stale-sibling maintenance records an `UnsafeReparsePoint` refusal as create-only `retained.json` beside the archive records, binding schema/run/source/creation identity and the original reason. After fresh marked-root, ordinary-path, real stale-owner and exclusive per-run lease checks, a matching bounded record leaves that tree untouched without reacquiring payload inventory. Repeated refusals are reported as a count; first/new/transient failures retain their diagnostics. This is a preservation decision, never a test pass, cleanup permission, intent or completion receipt. Malformed/mismatched/reparse records retain the tree for review. Explicit `Save-RSTestSandboxRunEvidence` does not honor that shortcut: after repair, it always verifies the complete current tree and preserves the old refusal record. Current-run closeout also always verifies normally. Other transient failures are not memoized. `Save-RSTestSandboxStaleRunEvidence -CandidateRunIds` may narrow maintenance to exact IDs but never widens stale-owner eligibility; an explicitly empty list selects nothing.
- The runner reports elapsed milliseconds for stale-sibling archive preflight separately from build/test execution. Controlled archival comparisons retain the exact synthetic tree, first-refusal setup, alternating repeated-scan/recorded-refusal timings and untouched payload/record checks; this scenario does not establish an organization-wide speed target.
- Runner-owned summary, retry-log and dashboard navigation uses the final evidence location. Native JSON, trace bytes and detached-disk receipts preserve the original execution paths as provenance; the create-only intent records their source-to-destination mapping. Startrail records, independent copied result artifacts, promotions, exact Resume checks and original verdicts are unchanged. This same-volume local retention is distinct from the separately governed external whole-run transport format and checked-in compact evidence. A standalone direct launch is retained on the next runner preflight after its owner exits.
- Tooling Pester tests that create scratch files, fake toolchains, or synthetic perf-run trees must use `New-RSTestSandboxScratchDirectory(...)` beneath the selected run. Pester uses the same `X:\RedSalamander.Perf` root as native suites; no auxiliary repository sandbox is permitted. The standalone vcpkg merge synthetic check creates a unique run beneath this root and removes only that exact run through the canonical no-follow cleaner; it never stages fixtures in or cleans repository `.build`. The runner's `TEMP`/`TMP` projection keeps Pester `TestDrive` state inside the current run.
- PowerShell sandbox containment must read current file attributes for every existing path component on every call, reject ordinary or dangling reparse components, and continue checking ancestors of missing descendants. Only file-not-found and directory-not-found permit a missing component; other I/O or access failures propagate. Fresh checks preserve exact marked fixed-local-drive root authorization, lexical containment, and alternate-data-stream rejection; they do not cache ancestor authority or establish an atomic concurrent-mutation guarantee. Governed Pester coverage retains unique owned fixtures, exercises Unicode/deep paths and replacement between calls, and restores any explicitly labeled in-process fault injection without modifying shared ownership markers or canonical source. After assertions, containment and source-scanner tests unlink only the exact synthetic links they created in finally blocks, preserving target data and witness files so completed tooling runs can archive safely. Absolute fixture junctions must not remain for the archive transaction; its refusal remains a failure.
- Run-archive security descriptors are acquired directly from the no-follow traversal's current FileSystemInfo objects using the Windows owner/group/DACL API and complete SDDL serialization. This avoids repeated provider setup; it does not cache security or byte identities. Provider-equivalent protected file/directory descriptors, every stream/content hash, metadata, stable pre-move acquisitions and independent post-move verification remain required.
- Native Full CI imports Pester 3.4.0 explicitly, matching the current suites' assertion and setup semantics. The artifact-writing lane and subsequent re-attestation inherit the initial build's vcpkg imports, configuration, include/link paths and runtime path. Governed test evidence outside the checkout and repository build diagnostics use separate upload artifacts so neither root is silently omitted.
- FileOperations real cross-volume and filesystem-capability coverage (including NTFS WOF placeholders) use the only sanctioned second-local-drive root. It is disabled by default and may enumerate or mutate another fixed local volume only with `-AllowAlternateVolumeTestRoot`. An enabled `path.local.alternate` entry in the primary root's `config\machine-resources.json` restricts selection to that exact `<AltDrive>:\RedSalamander.Perf`; without the entry, the explicitly authorized run retains fixed-volume capability discovery. It allocates through `SelfTest::AcquireTestSandboxOnVolume(...)` under exact `<AltDrive>:\RedSalamander.Perf\runs\<runId>\scratch\<suite>\<case>`, validates the same marker, and rejects non-empty unmarked roots. No other direct child may be created on the alternate drive.
- Nothing a test creates may expose a path outside a marked sandbox. A test never mounts, links (junction, symbolic link, hard link), shares, `subst`s or otherwise exposes a directory or volume that is not itself inside a marked `X:\RedSalamander.Perf`; the only mounted volume a test may own is a test-owned virtual disk file inside a marked sandbox, and no test passes a volume GUID it did not create to `SetVolumeMountPointW`. Every link a test creates lives in, and targets a path inside, the same marked sandbox, and each test-created SUBST drive or loopback administrative-share alias (`\\localhost\<drive>$\...`) names only a path inside one. Native fixtures call `Common::Testing::RequireSandboxedLinkTarget` (or `RequireSandboxedExposureTarget` for an alias) before the creating API, or use the guarded `CreateSandboxedSymbolicLink` / `CreateSandboxedHardLink` in `Common/Common.Tests.SandboxPath.h`; both link and target must be strict descendants of one marked base with reparse-free parents (the target leaf may itself be a guarded link, so cycles stay possible), a relative target resolves against the link's parent, and a drive-relative, rooted-without-drive, UNC, device or stream target is refused. PowerShell tests create links only through `New-RSTestSandboxLink` (validated by `Assert-RSTestSandboxLinkTarget`) in `Tools\Modules\Testing\TestSandbox.psm1`. A guard refusal fails the case; it is never a skip (an unreachable loopback administrative share stays an environment skip, but `ProbeLoopbackShare` reports a refused alias separately and the case fails). The source guard checks that the refusal branch consumes the result of its own probe. `Tools\Tests\TestHarnessSourceContracts.Tests.ps1` scans test sources (`RedSalamander/SelfTest`, `Tests`, plugin `*.Tests.*`, `Common/Common.Tests.*` and test tooling) for `SetVolumeMountPoint`, `DefineDosDevice`, `CreateSymbolicLink`, `CreateHardLink`, `FSCTL_SET_REPARSE_POINT`, `NetShareAdd`, `std::filesystem` link creation, `subst`, `mklink`, share and mount cmdlets and `New-Item -ItemType Junction|SymbolicLink|HardLink`, and fails unless each call site is inside an allowlisted helper whose guard precedes it; each allowlist entry records why. Sandbox cleanup never follows links or mount points (below).
  - Exception: three frozen terminal-engine evidence tests (`TerminalEngineCollectionDescriptor`, `TerminalEngineEvaluator` and `TerminalEngineGate0Harness` `.Tests.ps1`) create one unguarded junction each. Their bytes are pinned by the terminal-engine frozen-input closures, so they are allowlisted unedited. Each junction is self-contained: link and target both lie under `$TestDrive` or one scratch fixture. Under `Tools\Run-AllTests.ps1` that is inside the run sandbox; the `terminal-engine-gate0.yml` and `terminal-engine-round4-closeout.yml` lanes run them with a direct `Invoke-Pester`, where `$TestDrive` is the runner's TEMP on a disposable hosted runner. No other unguarded link is allowed.
- A test never mounts a volume it did not create, and no native test code calls `SetVolumeMountPointW` (`TestHarnessSourceContracts.Tests.ps1` enforces this). Mounted-volume coverage uses one test-owned virtual disk per run, provisioned by `Tools\Run-AllTests.ps1` through `New-RSTestOwnedVirtualDiskMount` in `Tools\Modules\Testing\TestSandbox.psm1` before the first FileOps process and torn down by `Remove-RSTestOwnedVirtualDiskMount` when the run ends. Provisioning needs administrator rights; it never requests or simulates elevation, and an unelevated run (the normal case) skips it, so F7 logs its mounted routes as skipped with the reason passed in `REDSALAMANDER_TEST_OWNED_VHDX_UNAVAILABLE`. Elevated, it uses only in-box tools and no new dependency: `diskpart create vdisk` makes a fixed 128 MB VHDX at `runs\<runId>\scratch\test-owned-vhdx\<name>\disk.vhdx`; the Storage cmdlets attach it with no drive letter, initialize it as GPT, create one no-default-drive-letter partition and format it NTFS. Before anything initializes, partitions or formats the disk number the attach returned, the pure proof `Assert-RSTestOwnedVirtualDiskBlankDisk` requires `Get-Disk` for that number to report exactly that number, `Location` equal to that VHDX path, bus type File Backed Virtual (15), partition style RAW and the 128 MB size; otherwise provisioning is refused and the image is detached and deleted without touching the disk. Before mounting, the pure proof `Assert-RSTestOwnedVirtualDiskVolume` requires the attached disk to be file-backed by exactly that VHDX, the volume GUID to resolve back to that disk alone, and no other access path to reach the volume; any other volume GUID is refused and the disk is torn down. A durable receipt (`runs\<runId>\artifacts\test-owned-vhdx\<name>.receipt.json`: VHDX path, mount path, volume GUID, stage) is flushed before the disk file is created and rewritten with the proven GUID before `Add-PartitionAccessPath` mounts the volume at the empty run-owned `...\<name>\mount`. Teardown runs in reverse (unmount with `mountvol /D`, detach, delete the VHDX, then the receipt) and stops at the first failure, keeping the receipt. When the FileOps suite did not finish and pass, `Run-AllTests` unmounts and detaches the disk but keeps the VHDX file in the run and rewrites the receipt with stage `detached`, so F7's retained mounted-route evidence survives with the run; attaching that file read-only shows it. A `detached` image is reclaimed with its run without elevation: cleanup refuses it if its mount directory is a mount point again or the image is attached, and deleting a re-attached image file fails rather than succeeds. Children receive the mount only through `REDSALAMANDER_TEST_OWNED_VHDX_MOUNT` and `REDSALAMANDER_TEST_OWNED_VHDX_VOLUME`, which the runner clears from every other child. `Tests\TestSupport\TestSupport.Tests.OwnedVirtualDisk.h` validates a handed-off mount without privilege: the exact run-owned path under a marked reparse-free parent, a mount-point reparse tag resolving to the named GUID, a file-backed virtual bus, that mount as the volume's only access path, and NTFS. A refused hand-off fails the case; it never falls back to another volume.
- Recycled test items are purged by the case that created them. A Recycle moves a test file into the user's `<volume>\$Recycle.Bin\<SID>`, outside every marked sandbox, so the Local provider's test build (`ENABLE_TESTS`) journals each Recycle Bin item its `IFileOperation` progress sinks see created (`PostDeleteItem` `newlyCreated`) for an original inside a marked `X:\RedSalamander.Perf`: the original path and the `$R` entry's file-system path, bounded, taken by the host through `RedSalamanderFileSystemTestTakeRecycledItems`. Recycles of any other path are not recorded. Every case boundary takes the journal and purges exactly those items, whatever the case's outcome: `SelfTest::RunCaseAttempt` after each Commands or Compare case body, and the FileOperations `RecordCurrentPhase` at every phase end, failed and skipped phases included. A Recycle still finishing when a suite's last case returned is caught by `SelfTest::PurgeRecycledTestItemsAtSuiteEnd`, which the Commands suite calls after the main window's file operations drain and the Compare suite calls after its last case; items it cannot purge fail the suite through a `recycle_bin_hygiene` result. `SelfTest::PurgeRecycledTestItem` deletes an item only after proving that the `$R` entry lies directly inside the current user's `$Recycle.Bin\<SID>` on the original's volume with reparse-free ancestors, and that the matching `$I` record (version 1 or 2) names that exact original, which must be a strict descendant of a marked sandbox and of this run (the self-test root, or `runs\<runId>` under the unified root or under the marked base on the original's volume, or the ad-hoc run root); it then removes the `$R` entry without following links and the `$I` record, and checks that neither remains. It never empties the Recycle Bin and never enumerates or touches any other item. The guarded `$I` open retries sharing or lock violations up to twice at 100 ms intervals. Each attempt uses the same no-follow open. The existing regular-file and ownership checks precede removal. An item it cannot prove, or fails to remove, and a journal that dropped records, fail that case. `Phase7_RecycleBinTestItemsPurged` exercises the Local file and directory controls plus an ordinary file and a read-only file selected together through pane F8. With optional confirmation disabled, expect two removed receipts and no app question. Check that both source names are gone. Match each pane file’s original ID and bytes to its journaled Recycle Bin entry and record the resulting read-only attribute before cleanup. This checks Windows Shell behavior. Explorer UI comparison requires a separate observation. Prove that the journal names exactly the four test items, that forged records (an original outside every sandbox, an entry outside `$Recycle.Bin`, a `$I` record naming another original) are refused without deleting anything, and that the purge leaves none of the case's items in the Recycle Bin. `Phase7_RecycleBinBatchDelete` (both the single-item and the batch progress sink) and `Phase7_RecycleBinBatchDeleteMultiBatch` require the purge to find exactly as many journaled items as the task recycled, so a sink that stops journaling fails them.
- FileOperations queue-state selftests must prove the queue state they assert. Tests that cancel a queued task must start the active holder first, wait until that task has entered operation and owns the active slot, then start the queued task, assert `IsWaitingInQueue()` before queued-cancel assertions, and fail fast if the queued task enters operation or completes before cancellation. Timeout diagnostics must include task ids, live/completed state, queue flags, progress, and HRESULTs for every task participating in the queue proof.
- Compare selftests that launch `RedSalamanderSearchService.exe --run-foreground` must create a JobObject with `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`, start the child process suspended with `CREATE_NO_WINDOW`, assign it with `AssignProcessToJobObject`, and resume the main thread only after assignment succeeds. The selftest-owned child must not share the broad runner's console-control lifetime, and it must not survive a selftest harness crash or timeout and hold SQLite/WAL or scratch-root handles into the next run.
- A selftest that needs a same-image process-table peer without running the child may launch its own executable with `CREATE_SUSPENDED | CREATE_NO_WINDOW`, assign it to a kill-on-close JobObject, and keep it suspended for the observation. Such a child never creates a window or receives input; the test closes the owned job and waits for that exact process before returning. This narrow fixture is separate from the captured-child helper, which resumes children after Job assignment.
- The canonical captured-child helper enforces the same console isolation. `test_support_child_process_runner_contract` observes the service probe's actual `GetConsoleWindow` state in addition to its existing stream, quoting, exit-code, restricted-inheritance, timeout-tree and cancellation controls. Duplicate foreground service checks preserve the child's output and trace its exact exit code and the primary writer's lifetime; a passing isolated retry alone does not establish the cause of a broad-run failure.
- Fresh ViewerPE harness children likewise start suspended with `CREATE_NO_WINDOW` before Job assignment. Their explicit standard streams use the restricted inherited-handle list and canonical concurrent pipe drains; both streams are bounded at 16 MiB and capture error/truncation fails the case. The existing private blocked-child fixture refuses readiness when `GetConsoleWindow` reports a console and proves exact Unicode markers on both streams, preserving its parent-message, zero-window, timeout, joined-root and empty-Job assertions. Hidden or inherited consoles are not a substitute for console isolation; all real-focus cases retain their warnings, desktop lease and restoration predicates.
- Viewer parent restoration records foreground and focused-child HWND/PID/thread identities separately. Exact read-only observation permits a stable child belonging to a different thread/process when it remains under the saved foreground root. It grants no restoration write permission: the original same-thread, input-freshness and permitted-foreground restrictions remain. The existing containment fixture checks cross-thread/process observation, changed/reused identities, missing GUI information, unrelated focus/foreground and an exact absence of focus.
- An admitted viewer-parent foreground restoration issues one foreground request, then observes the exact saved foreground and keyboard focus for at most two seconds. Foreign input queues complete that handoff asynchronously. Each observation rechecks saved HWND/PID/thread identities, focus ancestry and the captured last-input tick; new input, an unrelated foreground or changed identity aborts without another write. The observer never attaches input queues or focuses a foreign control. Its noninteractive ownership controls cover both allowed transient foregrounds and interference refusal.
- The ViewerWeb combo fixture releases its viewer instances, invokes the production shutdown export and pumps the production unload gate before releasing the library. A timeout fails the case and retains the module mapping through the fresh process exit; it never force-unloads live COM callbacks.
- Compare selftests that gate foreground SearchService readiness must poll the explicit service status for the intended pipe and must diagnose early child-process exit with exit code plus captured stdout/stderr. Query-performance and parity tests must establish service readiness before the first warmup query; the first query is not an acceptable readiness probe.
- Foreground SearchService readiness polling uses a scaled, bounded 30-second default. Freshly linked images and cold SQLite stores can legitimately spend more than 10 seconds in image verification and initialization before creating their unique pipe; successful warm starts still return immediately, and cases with a tighter semantic budget may pass an explicit override.
- A busy-pipe fixture must acquire and retain its client handle within one bounded deadline across listener destruction/recreation and connection races. A single `WaitNamedPipe` success is not ownership or a guarantee that the next open succeeds; missing instances can return immediately. Keep the existing query/status/shutdown/cancellation budgets intact, and cover a never-created listener with a deterministic bounded-failure control.
- The one-file parallel-search callback contract uses the `ENABLE_TESTS`-only `REDSALAMANDER_SELFTEST_SEARCH_JOIN_BEFORE_DRAIN_ROOT` gate for its exact normalized fixture root. It joins submitted workers without cancelling them before the first coordinator snapshot and requires zero remaining workers/one pending result. The gate is absent from production builds; its scoped override preserves inherited missing, empty and nonempty values. `FileSystem.Search.SelfTestJoinBeforeDrain` records the controlled state. Success, match-abort, arbitrary match failure and cancellation after a successful match must retain their exact result after the quiet point.
- Foreground SearchService fault-injection and first-query gates must use the process-aware status helper with child output capture. A timeout, broken pipe, or early exit must retain the child exit code and captured stdout/stderr instead of reporting only the client-side pipe HRESULT.
- Foreground SearchService broad-order cases that depend on a long-lived primary process, including cold-root refresh, duplicate-instance rejection, and local root-rejection fallback, must enable captured stdout/stderr and diagnose an early primary exit at the point where the process is expected to remain live.
- Compare selftests own foreground SearchService lifetime through the unique pipe: readiness requires a successful status response whose reported pipe matches that intended pipe, normal teardown sends the foreground-only graceful-shutdown request, and the child must exit within the case's bounded shutdown budget. `--max-requests` and incidental later status probes are not valid teardown mechanisms.
- Raw synchronous SearchService protocol fixtures share `ConnectSearchServiceFixturePipe`. Within the caller's scaled deadline it retries only missing-instance, busy-instance and semaphore-timeout connection failures. `WaitNamedPipe` does not wait for an absent instance or reserve an available one; a normal listener replacement after a status/query response is therefore not fixture failure. `search_service_fixture_connect_retries_missing_instance` independently proves bounded missing-listener refusal using more than one actual open attempt, so scheduler delay cannot make a one-shot helper pass, and proves connection to a delayed fixture-owned instance. The helper's optional attempt count is diagnostic; the busy-pipe case still holds a real accepted connection, proves queued-query blocking/cancellation and retains the existing short status/shutdown budgets.
- A failed decision-mirror step must place its specific reason in the per-case failure summary as well as the suite trace. Short-viewport conflict navigation failures must report whether the window, task and layout still exist, plus task completion/conflict state. Collect side-effectful witnesses before constructing failure text, so unspecified function-argument evaluation order cannot report their initial values. These diagnostics never replace the exact focus, visibility, action identity or engine-result assertions.
- Retained-host keyboard fixtures must deliver balanced modifier key messages to the owned host; `SetKeyboardState` alone does not update its cached modifier mask. The short-viewport witness checks the actual retained mask, one Tab delivery and cleared routed Shift while preserving the Win32 thread keyboard table. Scope cleanup also releases a routed modifier after early failure; this protocol does not inject global keyboard input.
- Whole-queue ordering probes own an isolated window thread and message-only windows. Prove the exact queue head before removing the owned witness, including independent child-input and intervening-message controls; unrelated work on the main UI thread must not decide the probe.
- Output-transaction fault fixtures must reach the injected operation, verify the one-shot was consumed, and clear every armed seam before fixture teardown on all exits. An existing-target collision is a separate negative control; it cannot establish write, flush or publication fault handling. Preserve exact prior bytes and absence of transaction siblings for each control.
- Multi-task File Operations UI fixtures obey the real admission policy. An existing-destination Copy stays exclusive when Queue changes to Parallel; prove its successor remains unstarted and publishes only after that conflict resolves. Seed retained successful transfers before the exclusive conflict. Two simultaneous inspection decisions may use a disjoint qualified native-only Move, with its immutable strategy and absence of data-transfer capacity proved before inspection; preserve both tasks' exact contexts and source/destination bytes.
- Standalone compiler-backed harness checks must archive their generated source, compiler diagnostics, success/failure-control receipts and exact validation scope beneath the marked root's `evidence/` before their live run owner exits. A `runs/<runId>/scratch/` directory is disposable and can be removed by the dead-PID sweep; it is not durable acceptance storage. Hash-verify copied evidence while the owner is still live, and distinguish a fresh rerun from any original receipts already lost.
- Before child tests launch, `Tools\Run-AllTests.ps1` must sweep parseable sibling run directories whose names match `runs\<timestamp>-<pid>-<guid>` and whose owner PID is no longer live. The current run id, explicitly allowed run ids, live-PID sibling runs, and unparseable/manual directories must not be removed by this dead-PID sweeper. Removal failures must warn and return failed cleanup rows; they remain visible evidence and must not silently turn into a green disk proof. Every sandbox run removal (this sweep and the exact-run `Remove-RSTestSandboxExactRunDirectory` used by `Tools\Clean-TestSandbox.ps1`) must first walk the whole run tree without following reparse points: a reparse-point directory is never enumerated. Junctions and directory symbolic links are then removed as links only (non-recursive delete of the link itself), so a link can never extend a deletion outside the run. A volume mount point (a mount-point reparse target naming `Volume{...}`) or any other directory reparse point without a link-only removal refuses the whole tree before anything is deleted: the stale sweep warns and returns a `Retained` row whose error names each such path, and exact-run removal throws. An orphaned volume mount needs `DeleteVolumeMountPointW` (or `mountvol /D`) by an administrator; test tooling performs that only for a disk it created and recorded. Before walking any run tree, both removals read that run's test-owned VHDX receipts. Elevated, each recorded disk is torn down in reverse order and the walk proceeds; a `detached` receipt's VHDX and receipt are deleted with or without elevation. Without elevation (for any other stage), or when a receipt is malformed, names a path outside its own run layout, or its mount directory names another volume, the whole run is retained (a `Retained` stale row, an exact-run throw, or `Failed` from `Tools\Clean-TestSandbox.ps1`) and the reason names the receipt path and the exact elevated recovery commands. `Clean-TestSandbox.ps1` dry runs warn about such receipts.
- Test tooling never performs legacy cleanup outside `X:\RedSalamander.Perf`; `-ApplyLegacySandboxCleanup` is rejected. `Tools\Clean-TestSandbox.ps1` is dry-run/`ShouldProcess` protected and may resolve and remove only one explicitly named direct-child `runs\<runId>` directory beneath the selected marked root. Historical outside-root artifacts are never enumerated or mutated by test tooling.
- Administrative `Clean-TestSandbox.ps1 -Apply` reuses the runner's live-owner/PID-reuse classification immediately before removal and refuses a parseable run with a protected live owner. Internal fixture teardown retains its separate exact-run API. Preview, WhatIf, absent targets and successful removal exit 0; failed removal emits `Status: Failed`, a warning and exit 1. Invalid path/root authority also fails with a nonzero exit.
- Explicit maintenance of manually named runs requires a reviewed exact-path inventory, provenance and active-process checks; an unparseable name is never ownership or automatic-deletion authority. Preserve useful results, original failures/skips and diagnostics under the selected root's `evidence` before removing obsolete scratch. A preservation receipt records original paths, destination, sizes, SHA-256 digests and the scope of retained content; independently verify stored bytes and revalidate the source tree before removal. Archive traversal never follows reparse points, and any recorded link targets remain metadata, never automatically recreated links. Restore selected regular files only into fresh contained scratch, never by expanding an archive over the active root. Retention does not promote evidence or change a historical test verdict. Existing validation-evidence runs and recovery bundles remain separate from scratch cleanup.
- Unexpected direct root children are not broadly authorized by maintenance. An explicitly reviewed empty remnant may be removed only after fresh containment/reparse checks and a nonrecursive empty-directory removal; unexpected content or changed ownership stops that operation. Do not add historical naming prefixes or arbitrary directory allowlists merely to silence an audit.
- Hosted CI follows [Build_UnifiedCI.md](../Build/Build_UnifiedCI.md). Pull requests run compiler-free tooling/security checks and formatting feedback. Meaningful main changes qualify after five continuous quiet minutes: native x64 and ARM64 test-enabled Release builds, regression suites and active assertion probes must both pass before either production Release/ZIP branch starts. Main native work serializes without cancelling an active heavy batch; obsolete queued admissions perform no native work. Debug, ASan, Full and shuffle-repeat qualification are explicit manual actions. There are no daily or weekly native builds; scheduled dependency/security/status checks remain compiler-free. Runner summaries and governed evidence are retained on failure as well as success. Cross-compilation alone does not qualify native ARM64 runtime behavior.
- `Suite PR` remains an explicitly selectable diagnostic subset of `Suite CI`, in the canonical test manifest's order and with its arguments; its historical name does not mean it runs in hosted pull requests. It excludes the in-product Commands/CompareDirectories/FileOperations suites, interactive-desktop entries and failure-classification reruns. Applicable local obligations follow the scoped validation contract; PR checks cannot discharge native or interactive acceptance. Explicit `Suite Full` retains its artifact-mutating build-toolchain checks, targeted rebuild and full re-attestation. Manual ASan qualification must prove sanitizer detection before ordinary contracts.
- Hosted-runner clones are fresh, shallow, and virtual: `Specs/TestRuns` (gitignored evidence) is absent, the protected Done-history base commit and the TestRuns archive contract commit are not in a squashed or shallow history, `GITHUB_RUN_NUMBER` is set, and the workspace volume reports no storage medium. Contracts that depend on those facts must skip with a named reason (archive and history Pester contracts), isolate the CI variable (the local build-number contracts clear `GITHUB_RUN_NUMBER`), or record a skip (`Fairstream_StorageKindProbed` when the probe returns UNKNOWN). Source audits resolve the repository root through the shared checkout-layout rule (`.git`, `RedSalamander.sln`, or `RedSalamander/RedSalamander.vcxproj`), never through the evidence archive. Performance budgets qualify optimized builds only; Debug records `diagnostic-Debug` timings.
- Runner preflight, artifact-mutating deployment tests and native Commands inventory must accept the same six-profile matrix. Inventory launches only the selected platform/configuration executable; no x64 Debug sibling fallback. Invalid profile names still fail before artifact mutation.
- The independent RedMonitor project owns `MonitorTest.exe --document-model-selftest` and the exact empty/BOM/unterminated/terminated/CRLF/blank/Unicode/line-budget read-export-read matrix and immutable snapshot lifetime across append, eviction, clear, and replacement. The test-enabled Monitor Chrome case owns injected open/save thread-construction failure through the production admission helpers, exact retained-state output bytes, zero copied text/active-tail bytes, and the three-size/five-repeat Release scaling drill.
- `PluginContractTests` must require each built-in filesystem plugin's `RunDebugSelfTests` export in Debug configurations. A missing expected export is a test failure, not a silent pass. Configurations that intentionally omit debug exports must report an explicit skip; if an optional export is present, the harness still executes it and requires its reported failures to remain zero.
- The isolated Terminal localized diagnostic fixture must shut down and observe the plugin quiet point, release its localization and owned module references, and witness that its exact copied module is unmapped before removing its scratch. These observations share the existing five-second unload deadline. An unmap timeout fails distinctly, and a failed removal reports the path and error code, category, and message.
- ViewerText snapshot handlers, their backing counters and the embedded-preview bridge use `ENABLE_TESTS` consistently across Debug, Release and ASan Debug. A test-enabled Release must exercise the same text/hex/diff and preview assertions; `_DEBUG` must not silently remove the observations while the cases remain registered. Ordinary builds with tests disabled omit these hooks.
- Compare `content_pending_elided` must hold real content workers at a bounded synchronization gate while asserting the initial folder-level pending state, then release them and require all 200 equal comparisons to finish with no surfaced items or pending state. Queue notifications on the calling thread must remain unblocked. A fast completed initial snapshot is valid product behavior, so file counts, sleeps or scheduler timing cannot establish the pending-state fixture. Gate timeouts fail explicitly, and teardown must release the gate and join workers before destroying callback captures, including after failure.
- Independent settings fixtures that delete and reseed an owned test app's target MUST flush prior submissions and reset only that fixture app's test-only coordinator lineage before setup. Keep the original app IDs and all within-case stale-source, external-write, backup and coalescing checks; resetting lineage inside a tested production write/refusal scenario is forbidden.
- The thumbnail size-transition fixture MUST establish and assert 48 DIP before the original 96-DIP command, then restore the captured original size. A repeated command at an already-selected size cannot prove cancellation; retain every completion, pending-count and cancellation assertion.
- The theme performance fixture retains all 240 real commands, original resource/animation limits and the System end-state assertion. Pair each 12-next/4-previous burst with its inverse and balance the tail, proving 120 accepted commands in each direction. Its independent real custom catalog MUST have a length that does not divide the original net 120 steps, and its complete prior theme definitions MUST be restored. Old and changed command sequences are different measurement fixtures, not paired performance non-regression evidence.
- The ordinary nonactivating FileOps remediation case MUST execute the existing owned-volume refusal and strict operation-path controls as well as its original queue, collision and parent-pin checks. The optional F7 benchmark retains those same controls; no disk is mounted by this pure refusal fixture.
- Synthetic FolderView fixtures must retain the backing names for every borrowed `FolderItem::displayName` until the view and its retained items are destroyed. Initializer-list name vectors are valid only for synchronous calls that do not retain the resulting items. Removal-focus ownership/selection fixtures must exercise the same assertions under ASan without substituting owning product fields or changing production behavior.
- `Phase6_LocalBandwidthThrottle` must measure whole-copy duration from the worker's published operation start, not the first UI observation. Its fixture deliberately defers the first observation by at least 500 ms while continuing to pump messages, so delayed polling cannot shorten the measured runtime. Preserve the 250 ms duration-lead allowance, sampled throughput checks and 250 ms cancellation limit; report observation delay separately from duration.
- Its cancellation clock starts immediately before `RequestCancel`, includes the call itself, and ends at the actual UI completion callback. Retain ordered handler-entry, request, call-return and callback ticks; emit their diagnostics only after delivery. Handler setup and a worker-only cancellation measurement must not replace that unchanged 250 ms callback gate.
- The R4A02 queue-after and don't-start fixtures hold the predecessor Copy at the test-only publication pause. The Delete must name the held Copy as its predecessor and leave the source directory intact while the pause is held. The explicit Queue case must accumulate nonzero queue-wait time before it can finish the Delete. Parallel interlock waits have separate telemetry. The cancellation case must finish with the source intact. Release and disable the pause on failure and after the decision witness.
- FileOps fixtures that temporarily change the shared transfer limit across UI ticks use the runner's saved-value helper and runtime settings owner; cleanup releases any real progress gate and drains workers before restoring the original limit. The test-only progress gate observes current task identities after actual positive bridge writes and before presentation throttling, remains cancellation-aware and bounded, and never supplies product admission authority. Source contracts protect these ownership boundaries; runtime assertions still prove the behavior.
- The R4A02 same-destination fixture must witness the first Copy at its bounded pre-consumption gate after prepared-scope publication and advisory before admitting the second Copy. The second prepared Copy must name that held predecessor in its overlap warning; canceling it must leave its destination members absent while the first Copy completes. Release the gate before worker cleanup on every exit, and retain the original workload and timeout.
- The NavigationView edit-suggest keyboard fixture parks the cursor on its owned edit host outside the suggestion popup, samples for pointer interference across its keyboard and DPI checks, and keeps the unselected-row, focus, and stale-result assertions. It retires the owned edit and popup before restoring the cursor and preserves the cursor on observed movement or failed teardown. Sampling cannot detect movement between observations or eliminate the final check-to-restore race.
- A test-enabled Release selftest that asserts an info-level File Operations diagnostic must explicitly enable that diagnostic level for the case and restore the captured settings afterward. It must not wait for an info record while relying on Release's intentionally disabled default.
- Loopback FTP fixture LIST serialization appends the fixed wire grammar directly and uses bounded decimal conversion for file sizes. Independent literal-byte oracles cover directories, known/unknown and maximum sizes, UTF-8 names, empty/missing/custom listings and fixture mutation; the 4,097-file, 64-render byte oracle remains. Entry lookup retains its original 298 checks plus the maximum-size oracle (299 total); Copy traversal retains all 142 checks. Do not cache mutable directory snapshots, omit rows, reduce the eight 4,096-file controls or change socket/operation deadlines.
- FileSystemCurl selftest compilation and its exported selftest entry point use `ENABLE_TESTS`, so the same provider proof runs in Debug and an explicitly test-enabled Release build while an ordinary production Release omits the export. The provider proof must use bounded loopback FTP endpoints and the public cross-connection Move path to cover both a `226` upload that retains a strict prefix and a complete-upload control. It must assert the staged `STOR`/`SIZE`/cleanup command shape, source/final/staging byte state, `ERROR_PARTIAL_COPY` on the short case, success on the control, bounded teardown, and mutation sensitivity when the independent staged-size comparison is bypassed.
- Portable ZIP creation must expand the completed archive into a new directory, validate the shared runtime-dependency manifest, authenticate the packaged Ghostty identity/DLL/notices against the receipt-bound shipping profile and canonical lock, start the packaged app through `--help`, natively load/free the packaged Ghostty DLL when the target architecture is executable, and run the matching plugin harness there with `--package-smoke`. Package-smoke mode validates load/enumeration/exports/schemas/capabilities for every built-in plugin but deliberately excludes Debug-only selftests and runtime-refresh probes. ARM64 package execution may be skipped on an x64 host only after full file/dependency and Ghostty identity validation; native admitted-product qualification must execute it.
- An admitted Ghostty upgrade must also dispatch `.github/workflows/ghostty-runtime-product-qualification.yml` on native ARM64 Windows. The lane must bootstrap the exact executable-tool commit in `vcpkg-tool.json`, materialize `vcpkg.json`'s independent `builtin-baseline` as the ports/version registry root, and use the repository `vcpkg-install.ps1 -Platform ARM64` entrypoint before compiling, so a fresh runner cannot depend on ambient headers, packages, or a stale tool checkout's version database. The executable checkout must remain on the tool pin while `-VcpkgRoot` explicitly names the baseline worktree; `VCPKG_ROOT` is insufficient because vcpkg ignores it when the executable already resides in a valid checkout, and treating the two pins as one checkout is invalid. Before compilation, the lane must import the pinned checkout's `vcpkg.props` and `vcpkg.targets` process-locally, disable manifest installation during MSBuild, bind `VcpkgInstalledDir` to the repository-owned ARM64 install root, and provide the same installed include root directly to the compiler. This setup is required because a native hosted image need not include Visual Studio's vcpkg integration; user-wide integration and ambient package paths remain forbidden. One positive build number binds its test-enabled Debug build, canonical runtime schema/load validation, complete Terminal plugin contracts, representative embedded-terminal Commands filters, production Release build, and natively executed clean-extraction ARM64 portable smoke. Selecting `REDSALAMANDER_TEST_ROOT` is not the same as authorizing it: because this lane launches native harnesses directly instead of only through `Tools/Run-AllTests.ps1`, it must explicitly initialize the selected exact `X:\RedSalamander.Perf` root and its ownership marker through `Initialize-RSTestSandboxRoot -AllowExternalInitialization` before the first direct launch. A direct harness that acquires sandbox scratch fails closed against an unmarked root, so an uninitialized root turns the Terminal contracts step into a sandbox-acquisition failure rather than a contract result. That root is outside the workspace, so its evidence must be uploaded as its own artifact; mixing it into a workspace-rooted artifact path has no valid common artifact root and fails the upload. Each representative Commands invocation must use its own runner-owned `REDSALAMANDER_TEST_ROOT`, so a preceding filter's valid run directory cannot become a later filter's disk-audit residue. A pointer-follow assertion inside a native lifecycle filter must prove the foreground-owned success path when the hosted desktop grants foreground ownership and the fail-closed, focus-preserving path when it does not; child focus alone is not proof that the app root owns foreground. Its runtime identity artifact path is `.build/TerminalEngine/Product/ARM64/terminal-runtime-identity.json` and required evidence uploads fail when any named artifact is absent. The release workflow must require this reusable gate before artifact builds. Cross-compiled ARM64 build and package validation remains required but does not replace this native product gate.
- Terminal runtime lifecycle selftests must inject every engine-construction stage after runtime load and prove complete reverse-order rollback: no Ghostty object, worker, callback registration, PNG system-callback lease, or loaded runtime may survive. A second initialization attempt must fail without replacing the live engine. The production OSC 52 callback must be exercised through the admitted DLL and prove exactly one `BUSY` reply per callback, no inner engine retry while the terminal mutex is held, and payload coalescing while UI work is pending. Output-ready and Kitty-ready wakes must use typed posted-payload registry tokens carrying the session generation; teardown tests drain the registry, reject stale tokens, and prove a failed/closed post clears its pending gate. Snapshot fixtures must call `renderStateEndUpdate` before any state/cell traversal and distinguish successive styled generations. Reader-thread COM/WIC initialization failure must be observable while leaving text rendering available.
- Both reusable official build paths must set `VcpkgXUseBuiltInApplocalDeps=false` before invoking `build.ps1`. Build receipt publication consumes each project's vcpkg tlog as output evidence; the pinned PowerShell copier records copied destination paths under the selected output directory, while the built-in copier records package source paths that must remain rejected by the receipt boundary.
- Both the reusable build and admitted-product bootstrap must compare the positive
  `schema-version` in `scripts/vcpkg-tools.json` at the executable pin and ports
  baseline before checkout/bootstrap. The executable schema must be greater than
  or equal to the baseline schema. This compatibility preflight fails before
  dependency installation and directs a baseline bump to update
  `vcpkg-tool.json`; cache hits or ambient tools cannot bypass it.
- `.github/workflows/asan.yml` is the explicit manual x64/ARM64 `ASan Debug` qualification entrypoint; it has no schedule. Before accepting a green harness run, it must invoke the opt-in `--asan-seed-heap-overflow` probe, require a nonzero result with an AddressSanitizer diagnostic, and then run the ordinary contracts successfully. `_DISABLE_STL_ANNOTATION` remains documented technical debt for non-ASan vcpkg dependencies; the seeded proof covers ordinary heap detection, not STL container annotations.
- `.github/workflows/nightly-flake.yml` retains its historical filename as the explicit manual shuffle-repeat lane, with no schedule. It stays separate from PR CI, builds the Debug self-test artifact, runs `Tools/Run-AllTests.ps1 -Suite All -SkipBuild -SelfTestRepeat 5 -SelfTestShuffleSeed <seed> -ClassifyFailures`, and uploads the runner-owned `REDSALAMANDER_TEST_ROOT` tree as `selftest-artifacts-nightly-shuffle`. `nightly-ci.yml` likewise performs explicit test-only qualification; its Full default, fixed diagnostic scopes and architecture choices are governed by [Build_UnifiedCI.md](../Build/Build_UnifiedCI.md).
- Hosted Windows checkouts enable Git long paths before checkout. The shuffle-repeat producer
  and consumer use the same VS 2026 runner family; the consumer initializes its governed sandbox
  and verifies/rebinds the unchanged portable attestation before testing. Its evidence upload
  requires a nonempty selected root and fails for missing files, never falling back to a drive root.
- Hosted CI/Full and shuffle-repeat UI qualification use `Invoke-RSWithHostedTestDesktop` from
  `Tools/Modules/Testing/HostedTestDesktop.psm1`. The ephemeral runner must offer a driver-enumerated
  32-bit mode of at least 1920×1080 scaled for the display coordinates, and expose at least
  1800×1000 of work area in those coordinates. The wrapper
  records display, session and foreground ownership, preserves an already sufficient display,
  and restores a changed mode on success or failure. Unsupported setup or failed restoration
  fails qualification. Local invocation is refused; native assertions, warnings and desktop leases
  remain authoritative. The PR suite keeps its noninteractive scope.
- The explicit hosted `DesktopProbe` diagnostic reads window-station, calling/input/foreground
  desktop names and their individual access errors without building, input, activation or
  display changes. Missing or access-denied names remain unknown. The same facts accompany
  the hosted display wrapper's diagnostics; neither their collection nor a successful probe
  establishes native interactive coverage or grants foreground permission.
- Project GitHub-hosted native interactive entries request a foreground boundary on the rendered
  `Default` desktop through `REDSALAMANDER_HOSTED_TEST_DESKTOP=default`. Only an entry holding the canonical
  interactive mutex may enter this fixture; noninteractive entries and local/self-hosted runs retain their
  current desktop. The fixture requires this project's GitHub-hosted runner, `WinSta0` and
  `Default` for both the calling thread and input desktop. It retains one non-inheritable desktop
  handle and explicitly directs contained children there through `STARTUPINFO.lpDesktop`. Alternate
  Win32 desktops do not provide valid WGC capture items on the selected hosted images. The child
  starts only after a dedicated worker has verified its inherited WinSta0/Default thread desktop and
  the Default input desktop without replacing its inherited desktop handle, then created a neutral window and
  verified real foreground and native focus ownership. This supplies a live restoration
  boundary without using a foreign process. No input desktop is created or switched.
  The neutral window is created without activation; only after verifying its own foreground,
  focus, desktop and thread/process identity may its owning thread clear the no-activation
  and tool-window extended styles, preserving all other style bits and verifying the result
  without a new activation request. This makes the owned boundary eligible for automatic
  return after a modal viewer closes; it may appear on the hosted taskbar until the entry ends.
  Restoration uses bounded message-aware waits that continue to check
  the original window identity and input desktop, preserving the existing deadlines. After one accepted
  original-foreground request, a transient null foreground or the owned boundary may be observed while
  waiting; any other foreground fails, and the original foreground and native focus must still be verified.
  The neutral thread services its message queue throughout the entry, restores the original
  foreground window and native focus only while the fixture owns foreground (or verifies an
  already restored original), and is joined before the retained desktop handle closes. Setup or retirement
  failure fails qualification; a setup witness alone does not prove screenshot or input coverage.
  Original-foreground focus is sampled with the documented `GetGUIThreadInfo(0)` foreground-queue
  operation, not a queue inferred from the HWND's reported thread. Console ownership can be remapped;
  that mechanism is not proof of any particular historical failure. The saved HWND/thread/process must
  be valid and still foreground before and after the query. A fresh structure and immediate saved error
  are mandatory. Returned active must identify that exact original top-level root; invalid or transitional
  active facts fail the conservative witness rather than being normalized. A nonzero focused window is
  independently identified by HWND/thread/process and `GA_ROOT`, with its identity checked twice. It must
  remain related to the original root; it need not be the top-level HWND or share that window's owner.
  Null focus is valid only after a successful query with a verified active original. Query failure never
  means null focus. The separate originally-empty-foreground path still verifies emptiness after retirement.
  The saved focus identity is immutable through acquisition, the owned hotkey callback and retirement.
  No activation or input write occurs inside its read-only brackets. Owned-boundary readiness continues
  to use that window's real owner-thread `GetFocus`, not an original-foreground sample.
  As a conservative hosted-fixture admission rule, a related cross-process/thread focus grants read-only
  observation only. The fixture refuses acquisition before any foreground/input write unless the saved
  state permits the canonical restoration-write predicate (null focus or focus sharing the original's
  reported thread/process). This is an authority choice, not a Win32 ownership guarantee. An already
  restored related cross-owner state can be observed without a write. Restoration targets only the
  originally saved foreground HWND, never a returned active/focus HWND. While the owned boundary or
  permitted null transient is foreground, retirement makes no original-focus `0` query; only after the
  original is foreground may the saved exact focus be compared. Existing single-request and 1,500 ms
  message-aware waits remain, with no focus rebasing, foreign-focus write, attachment, retry or waiver.
  A foreign-foreground refusal captures current, saved/current-original and owned-boundary
  HWND/PID/thread/class identities with UTC capture times at the rejection boundary, without
  window titles. Diagnostic enrichment is best-effort and never changes the refusal,
  restoration authority, input policy or deadlines. Fatal diagnostic exceptions are not
  suppressed and follow the existing owner-thread propagation.
  Startup cancellation never waits on an in-flight window API: the worker checks it before each
  subsequent activation step and readiness, while the original API may still complete. A ten-second
  worker-join threshold records a failure, but the mutex-owning caller stays inside the fixture
  until that worker actually exits. Never defer foreground work beyond the interactive lease.
  Existing hosted workflow supervision terminates the owning process if native retirement never
  completes. Desktop handles and synchronization objects retire only after the join.
  Retirement preserves simultaneous action, restoration, join and
  handle-release errors; a timeout is never reported as successful restoration.
  The entry wrapper also records the captured setup ErrorRecord identifier/category and
  exception tree before rethrowing the original record. It traverses aggregate branches
  without deduplicating potentially distinct causes and retains existing exception types,
  visited nonaggregate messages, HResult, Win32 NativeErrorCode and bounded stack text. Aggregate
  composite Message getters are never read; an [aggregate-summary-omitted] marker replaces them.
  Diagnostics bound tree traversal and emitted text, not arbitrary property-getter allocations, to
  depth 8, 32 exception nodes, 1,024 characters per field and 16,384 UTF-16 characters
  overall, with explicit truncation markers. They query no fresh native/window state and
  dump no environment. Nonfatal formatting/sink failures preserve the primary setup error;
  the existing fatal diagnostic exception policy still propagates.
  A failed `GetGUIThreadInfo` saves its original error before any failure-only observations.
  Its private exception context distinguishes actual `queryThread=0` from the expected original
  window thread, and retains the original window/process, input
  structure size, pointer width, closed call stage and already captured original identity.
  It reuses the safe diagnostic fallback for one read-only sample of the original window's
  validity and thread/process relation plus current foreground. These sequential observations
  are non-atomic; output GUI fields from the failed call are unspecified and are not consumed.
  Requested arguments, the fresh failure sample and its validity markers precede the potentially
  longer saved identity so the existing field cap preserves the new facts. Observer delegate and
  captured-parameter storage are constructed only in a helper reached after the query fails;
  the successful query method must not acquire that observer closure.
  Missing observations never replace the saved error or authorize activation, attachment,
  retry, a different target, unknown focus, a skip or successful qualification. Code 87 alone
  establishes no layout, access, lifetime or historical failure cause.
  The separate, read-only `DesktopProbe` observation compares exactly one HWND-derived-thread
  `GetGUIThreadInfo` query with one documented foreground-thread (`0`) query. Four HWND/thread/process
  samples bracket those queries; any null identity or disagreement prohibits interpretation. A missing
  explicit thread is reported without substituting a second `0` query. Each query initializes a fresh
  structure, saves its failure code immediately and reads GUI output fields only on success. One bounded
  256-character-buffer class read occurs inside the first bracket; console classification requires a known
  class and stable identity, never a process-name assumption. Process/OS architecture and pointer width are
  retained so an ARM64 job cannot silently be described as a native ARM64 query under emulation.
  This non-atomic diagnostic opens no new handles, enumerates no windows and grants no input or restoration
  authority. It does not retry, replace `ReadFocus`, infer a missing input queue from error 87, or establish
  a historical cause. Unknown GUI/class results remain evidence, not acceptance or a focus waiver.
  The managed inline implementation binds its normalized source template to the cached type.
  A missing or mismatched private identity fails before native initialization and requires a
  fresh PowerShell process; reimport must not silently keep an older implementation.
  Worker completion signalling is not a positive foreground-readiness witness. Multiple
  wrappers may carry the same worker failure; their labels do not prove independent faults.
  The existing complete retirement exception chain remains logged before propagation,
  preserving the nested boundary cause hidden by PowerShell's outer invocation message.
  The child uses the existing native warning and original focus/input assertions. Its containment job
  must drain before the process-desktop scope retires, the original foreground and native focus
  are restored, the desktop handle closes and the interactive mutex releases. A foreign desktop or
  foreground change is preserved and fails the fixture; failed setup, restoration or handle retirement also
  fails. Preserve both the native and restoration error when both occur. Foreign window actions
  are limited to the explicitly approved hosted ARM64 stock-surface requests below. Never change
  foreground-lock policy or input queues. A setup witness alone does not establish
  native handoff, screenshot or input coverage; those cases still require actual execution on
  each architecture. R0ePaired retains the original desktop for both historical and
  current sources. Adapter selection clears an inherited request when this role does not
  select the fixture, then restores the caller's value. Fingerprints bind the requested
  desktop fixture separately from user-interactive capability; a successful filtered
  diagnostic remains NOT_EVALUATED.
  Active direct hosted callers, including native reusable builds, shuffle qualification and
  current Ghostty product Commands, select the same fixture and restore the caller's request.
- The project adapter may opt native ARM64 GitHub-hosted `ReleaseTest` and interactive
  `Qualification` entries into stock-surface preparation immediately before their Default
  boundary, while the same interactive mutex is held. The startup exception permits only one
  ordinary `WM_CLOSE` each for the foreground stock `Microsoft account` WWAHost surface,
  `Search` SearchHost surface and exact WSL update startup console, after exact path, title, class, AUMID, session, WinSta0 and
  caller/input Default checks and captured HWND/thread/process revalidation with a held process
  handle. A denied foreign-thread desktop query is retained as diagnostic, never as positive proof.
  The WSL console additionally requires the System32 `wsl.exe` image and console title/class,
  empty AUMID, a held process creation time matched to query-only CIM, and exactly the parsed
  arguments `--update --confirm --prompt-before-exit`. Missing or mismatched evidence refuses
  the close; one request may retire only a destroyed or hidden non-foreground original HWND
  within five seconds. No WSL command is executed and no process is terminated.
  If the next foreground capture lacks an HWND, thread or process identity after an approved
  stock surface retires, preparation waits one polling interval and captures again with the
  full desktop and identity checks. An unavailable identity on that retry fails setup.
  During startup, a hidden console with the exact WSL image, title, class and AUMID stays
  observation-only within the existing startup deadline. Observe fresh foreground snapshots
  until a safe foreground appears or the visible updater can undergo full authorization.
   Persistent hidden foreground fails setup at the deadline. The source contract includes
   the hidden-console observation state in the exact list that bypasses Unknown-refusal
   process enrichment. The allowlist is for observation and supplies no close authority.
  The same opted-in entry may apply the WSL check once at retirement, after the contained
  action returns native exit code 0 (pass) or 1 (test failure) and its process-desktop scope
  retires under the mutex. Successful cleanup preserves the original native exit code.
  The candidate must be a separate foreign foreground window while the owned boundary and
  saved original/focus identities are live on Default. The captured HWND, thread and process
  must match the boundary observation before authorization and before the close. A WSL process
  instance already closed at startup cannot receive another request. Only the exact updater is
  eligible at retirement. The boundary still verifies original foreground and focus and reports
  any independent failure. The create-only `retirement-wslstartup-intent.json` and
  `retirement-wslstartup-result.json` use the startup audit directory and source identity.
  The intent also records the native exit code.
  Search retirement accepts a destroyed HWND, or the same non-foreground HWND when hidden or when
  DWM successfully reports exactly shell-cloaked mask 2; all other states fail within five seconds.
  The account-to-Search transition is observed for five seconds after account retirement. A
  verified same-session Progman shell is recognized only by `GetShellWindow`, exact Explorer
  image and revalidated HWND/process. The same-session GitHub compute-agent console is recognized
  only by the exact `%ProgramData%\GitHub\HostedComputeAgent\hosted-compute-agent` image and title,
  `ConsoleWindowClass`, and a successful no-AUMID result. It is observed without any close request;
  the subsequent owned boundary still proves foreground, focus and restoration. Unknown foreground
  surfaces fail closed. Start/completion
  and each close intent/result are retained create-only under the marked test root. There is no
  kill, input injection, foreground-policy change or permission to dismiss any other window.
  The adapter clears and restores its opt-in; local, x64, self-hosted, other-repository and
  R0ePaired roles never perform the stock-surface actions. Fingerprints include this opt-in.
  This preparation does not waive native foreground, input, capture or qualification assertions.
  If direct foreground acquisition is refused, the native x64 hosted runner selected by the
  `default` desktop request or the ARM64 runner with its stock-preparation opt-in may
  use one registered Alt+F24 handoff to its existing neutral window within 500 ms. This
  earlier runner prelude is an explicit inline .NET fixture contract: it precedes the
  child suite's warning and injects only the registered nontext chord. Product input
  retains the canonical native warning and its lead time. The window's real hotkey
  procedure rechecks Default input desktop, original HWND/process/thread/native focus
  and owned target identity before activation. Held modifiers or F24 reject admission;
  cleanup releases only acknowledged inserted keys in reverse order, retires registration
  and subclass, and keeps the delegate alive through window-thread drain. Actual foreground
  and focus must still be proved after key release; errors remain failures. Local, emulated,
  self-hosted, other-repository and paired roles never use this keyboard prelude.
  Their evidence uploads retain `artifacts/native-process-exits` from unarchived runs as well
  as completed evidence. Sealed historical Terminal evaluation/closeout lanes retain their
  reviewed historical desktop context and cannot qualify the current product.
- Theme-cycle animation fixtures explicitly select the supported reduced-motion Off setting and
  restore the inherited UI settings; they must not depend on a hosted image's OS animation default.
  The dedicated reduced-motion case still selects On and checks its complete atomic presentation.
  The fixture-restoration case starts from On, exercises all original animation timing assertions,
  and proves that On is restored. No timing, memory, handle or retention budget is relaxed.
- The FileOps long-note overflow fixture has 520 diagnostic lines, retains the greater-than-4096-pixel
  requirement at every tested width/DPI, and requires more than 520 laid-out lines. The independent
  volume control may reuse the existing run-owned VHDX when no authorized alternate fixed volume
  exists. It must validate that exact mount through `EvaluateOwnedVirtualDiskMount`, reject a
  foreign or same-primary volume, and retain exact bytes, progress overlap, the 30-second ceiling
  and the 1.35× isolated-time gate. No mounted volume is created or adopted by native test code.
  Product operation arguments use `TryMakeOwnedVirtualDiskOperationPath` only after fresh validation
  of that exact mount and volume. Only strict child paths can resolve to the owned volume GUID;
  roots, escapes, foreign mounts, drive-letter aliases and physical volumes are refused. Seeding,
  byte inspection and cleanup retain the marked mount path. Product reparse-boundary refusal stays intact.
- Failure classification is blocking evidence, not a pass policy. `FLAKY` means an entry failed and passed on retry; for in-product suite failures it requires the failed cases to pass under `--selftest-case` and then pass shuffle triage. `REGRESSION` means retry evidence failed again, including any shuffle-triage seed that reproduces the failure. `ISOLATION_SUSPECT` means an in-product suite failed and failed cases passed under `--selftest-case`, but shuffle/order triage evidence is missing. Shuffle triage attempts must preserve their `shuffle_seed` in `retry_attempts`. Focused subset runs with `-CaseFilter` must still use failed-case retry plus shuffle triage, preserving the original subset filter for shuffle attempts instead of falling back to a whole-entry retry. When a native suite implements seeded/repeated order by dispatching one exact case at a time, that exact-case replay remains suite/shuffle context for classifier proof; only the runner's failed-case retry is isolated evidence. All non-`PASSED` classifications must keep the aggregate run exit code non-zero until the underlying test is fixed, replaced, or explicitly tracked through the reviewed quarantine process.
- Before every Commands case dispatch, including the normal single-pass order and seeded/repeated exact-case order, the harness must close same-process non-main top-level windows, exit inherited native menu mode, clear test-owned menu-hover overrides and the visible theme-cycle overlay, verify the main window is enabled, reset shared pane/transient state, and reactivate it. It must then prove stable FolderView focus, pump a bounded directed-input/message quiet point, clear navigation and incremental-search transients again, and re-prove FolderView focus before dispatch. This second clear/focus proof is required because input and teardown completion from the preceding case can arrive after the initial activation. A failed isolation boundary must be recorded as that case's failure instead of running the fixture against inherited UI state. Fail-fast bookkeeping may skip this cleanup after the first recorded failure because remaining cases do not execute.
- A failed notified foreground handoff records whether the activation guard was evaluated and passed and whether the foreground request was attempted and accepted. Include scalar owned-window, thread, session-query and desktop-availability witnesses without window titles or user paths. These diagnostics do not replace the required foreground and focus checks.
  ViewerSpace keyboard activation failures retain the same separate direct, hotkey and post-release
  observations, including input ticks and desktop-query errors. Diagnostics are recorded after the
  existing actual-foreground observation and cannot grant activation or replace its assertion.
- Preserve separate direct and dispatched-hotkey observations, including the activation-blocker state immediately before each request, foreground identity at its boundaries, last-input availability/tick, and target/foreground GUI-thread and desktop-query status. Unknown values remain explicitly unknown; these observations do not grant foreground permission or replace the activation checks.
- After an ordinary foreground handoff's real dispatched hotkey is refused and its inserted keys are fully released, at most one guarded owned-window foreground request may run within the original deadline. Record it separately; require the unchanged actual foreground and focus checks. Strict hotkey-witness admission never accepts a post-release request.
- A same-process Commands case that delivers confirmed `WM_ENDSESSION` may validate persistence without performing normal teardown, but its test-only cleanup must reset both the runtime-settings save owner and every committed-shutdown gate before later cases run. In particular, the main-window command gate and host prompt-shutdown state must be restored; leaving the window alive while retaining production shutdown state is invalid suite isolation.
- Every invocation of `cmd_fileops_durable_store_safe_mechanics`, including repeats and replays,
  uses an unused child of its owned case sandbox. Keep prior oversized/rejected fixture records
  for evidence without inheriting them into the next invocation. Preserve immediate private-name
  disappearance, retained-reader bytes, prior-target integrity, entry/byte limits, reparse rejection
  and concurrent-reader assertions unchanged.
- Private settings-save children run the exact Commands selection with the process-lifetime
  no-activation guard. They use owned settings state and directed messages, including the real
  `WM_ENDSESSION` handler on the child window. An ordinary Commands run keeps its desktop lease.
  The parent services its bounded UI message queue while probing child exit. Preserve the scaled
  12-second deadline, natural exit, contained timeout and dispatched-message diagnostics.
  Configure the child with the canonical child-only Unicode environment block, never temporary
  parent environment overrides. Probe exact parent environment invariance while pumping and
  after child exit, including missing versus present-empty values. A nonzero child exit
  identifies the child mode, PID and exact exit code before artifact retention. Preserve
  the failed attempt's fresh, bounded child results, startup and Commands traces and
  shutdown witness in its compact archive before a retry rotates the suite directory.
  The child log and shutdown limits are shared by capture and archival.
- A failed `DirectoryInfoCache.ReadDirectoryInfo` performance row from a test-enabled
  build records `value1=1` when the cache found a registered provider and `value1=0`
  when no provider matched the cache context. The return HRESULT and case verdict
  remain the original observations.
- An empty Shortcuts grid copy follows DxUi's unhandled no-op contract. Retain the selected-copy
  positive control, then require the empty action to be unhandled and preserve the exact system
  clipboard text, fallback text and sequence; clearing the clipboard or reporting a handled
  empty copy cannot satisfy this control.
- Find Files' queue-order probe services window-creation notifications only on its private
  message-only-window thread before posting its ordering witnesses. No messages are pumped
  during the assertions. Child input, unrelated application work and a DWM nonclient-rendering
  notification must each block result draining until that exact preceding message is removed;
  the production guard still observes the unfiltered thread-queue head.
- Batch Rename's normal test snapshot/mode-switch helpers may settle owned current work within
  the existing bound. Their explicit immediate mode performs no such wait. The existing blocked
  provider fixture uses immediate observation and dispatch to require disabled mode switching,
  refusal without partial Manual seeding, then enabled switching with complete names after release.
- The native-enumeration rejection fixture must leave MFT seeding eligible, inject a malformed-data
  failure as a hard-error control, then reject a valid native enumeration with
  `ERROR_INVALID_PARAMETER`. Require a reported tracked-root traversal, exact candidates before
  and after rename/delete/create, and no native-complete flag. Do not widen root scope or accept
  partial candidates.
- A broad command-dispatch smoke case MUST NOT invoke commands whose contract performs a whole-runtime reload from durable or machine-local settings, such as `cmd/app/rereadAssociations`, or begins provider/OS lifecycle preparation before user confirmation, such as `cmd/pane/disconnect`; those commands require dedicated deterministic cases. After a smoke-dispatched command can alter navigation or presentation state, the smoke fixture MUST restore its in-memory settings snapshot, both pane providers and paths, and each pane's live display mode, sort key/direction, and visibility options, then prove both current-folder enumerations have settled before dispatching the next command. Restoring only the settings object does not reapply already-mutated `FolderView` state, and matching path text alone is not quiescence evidence.
- A Commands case that asserts navigation-shell stability after changing a pane provider/path or focus MUST pump pending messages and observe a bounded quiet baseline across repeated samples before capturing refresh/path/focus counters. A single matching snapshot is not sufficient because queued provider and focus notifications can invalidate it immediately after capture. The Refresh-shell fixture captures its protected counters from the final quiet sample and dispatches Refresh immediately; it must not insert another focus helper/message pump between baseline capture and the command. Timeout diagnostics for this fixture and drive-menu focus restoration are formatted after the wait so their state describes the observed result.
- The drive-menu navigation-shell case compares copied live provider drive roots, order and value-presence facts before opening, in the full popup snapshot and after dismissal. It does not require a host to expose two drives or compare changing free-space text. A separate exactly-two-row, display-only fixture exercises the actual ContextMenu renderer with different value widths and requires nonempty shared value-column boundaries within 0.5 DIP. It creates no drive or volume and dispatches no navigation. The live menu's owner, ordering, bitmap, dismissal, shell and focus assertions remain mandatory.
- Commands post-settle foreground diagnostics compare and describe the same captured HWND. The narrow observation adapter records HWND/PID/thread/class, explicit unavailable metadata/errors, UTC FILETIME in 100 ns units and monotonic tick without cursor, physical-input or title sampling. These sequential observations are not atomic ownership proof. A later reacquired HWND/PID cannot identify the owner at an earlier failure. The source-contract guard in `Tools/Tests/TestHarnessSourceContracts.Tests.ps1` preserves this privacy boundary and unchanged admission/refusal behavior.
- The ViewerSpace static-cache hover case acquires its existing warning-gated desktop lease before
  parking the cursor on the owned non-client area. It clears retained hover state and pumps real
  paint and timer messages until it observes a settled scan and a recorded idle cache frame.
  A prior hover or pointer over the client must not prevent this baseline. A foreground or pointer
  ownership loss during warmup fails the case. Keep the real tile-hover, cache hit, generation,
  record-count and tooltip presentation assertions after the baseline. Cursor moves must target
  the viewer or its expected native child while its owning top-level window has foreground.
  Each standalone tooltip sample must still hit its measured tile with the real cursor.
  On ownership loss, describe the captured foreground and pointer windows with the Commands
  window observation adapter. Use the same HWNDs as the assertion and retain their available
  process, thread, class and timing metadata.
- The repository's hosted native ARM64 Default desktop with stock preparation runs this
  live ViewerSpace case first in each unfiltered, single-pass Commands entry, including
  seeded failure triage. A foreground console has covered the live pointer in both ordinary
  and seeded orders. Build the ordinary or seeded execution order before moving the live case
  to the front. Keep the relative order of every other case, the ordinary per-case warning and
  isolation, and the original failure classification. Case discovery and local, filtered and
  repeated runs keep their normal order.
- A Preferences Commands fixture that backs up canonical settings drains prior saves before capture
  and restores the original file identity together with its saved coordinator lineage. A retained
  runtime snapshot from before an internal asynchronous commit must still persist after rollback.
  The focused File Operations Copy links case checks that sequence with an owned app ID and verifies
  that a later independent settings revision still rejects a stale save.
- The main menu top-level mapping case first acquires a visible menu bar through the existing View
  command and restores its observed prior visibility. Raw indices, retained labels, screen geometry,
  and hit tests apply to the live visible surface in each case order.
- Failure-only process enrichment is separate from that narrow HWND sampler. Query only the captured HWND/PID, retain query-only noninheritable process handles through the final HWND/thread/PID relation sample, and report per-API availability/errors, creation time, session, any-job membership and bounded parent creation compatibility with NTSTATUS. The hosted boundary may capture minimal original-process creation identity at entry; extended queries remain failure-only. Known image categories are fixed; unknown images stay `other`. Log only canonical SHA256 of the exact UTF-16LE image-path bytes, never the raw path, arbitrary basename, title or command line. Sequential relation stability does not eliminate HWND ABA, parent creation compatibility is not creator/ownership proof, and any-job membership is not exact test-job membership. These facts never authorize close, input, restoration or another activation attempt. Existing help-case fake controls and focused source guards cover the variant; live native query outcomes remain separate evidence.
- Hosted ARM64 stock preparation also captures minimal creation identity and UTC from its already held query-only process lease before the existing HWND/PID/thread recheck. Its completion retains only the first minimal foreground snapshot and the existing last-observation record, with observation counts. An Unknown refusal invokes the same managed observer synchronously on that exact tuple and borrowed lease; it never reopens the captured PID or selects a new foreground target. A positive captured creation time must match before parent enrichment; unavailable facts and changed relations remain explicit. Extended work is failure-only: one child read, at most one parent read and one final relation check, with held leases through that check. Nonfatal enrichment failure preserves the original refusal; fatal diagnostic exceptions follow existing propagation. These snapshots cannot establish background-process absence, process creator or hosted-runner ownership, and grant no additional stock classification, close, input, restoration or retry authority. Existing observation windows, polling, interactive leases and approved close predicates are unchanged. Managed fake controls and the durable source guard cover this pre-boundary variant; a compiler-free pass does not qualify actual ARM64 query outcomes.
- On GitHub-hosted native ARM64, the adapter uses the existing stock-preparation role selection to set the default terminal for new consoles to Windows Console Host. It records both verified delegation settings with the source and attempt in the lane evidence. In run 44665794670, Terminal windows took foreground during Commands and the fixture refused foreign foreground restoration at retirement. Retain that refusal and all ownership checks. The native replay verifies the effect on the affected Commands cases and retirement.
- Positive text/keyboard fixtures recheck native focus and foreground ownership by the admitted popup or its children immediately before the action after message pumping. Compare and diagnose the same captured HWNDs. Lost ownership is a failed prerequisite, never a skip or permission to reacquire foreign foreground. Background-negative controls retain logical targets and require no native text-session activation.
- The Commands two-pending-task reflow case verifies visible decision geometry before and after
  resizing. Its background replacement trial scrolls above the focused task and checks the
  exact retained disclosure by raw UIA identity at its existing viewport position. It verifies
  list scroll, native focus, foreground, and the absence of another task's default or Escape binding separately.
- The conflict hide/reopen case, `cmd_pane_fileops_conflict_close_hides_escape_cancels_snapshot`, has a
  fresh walkthrough mode selected by setting `REDSALAMANDER_SELFTEST_LONG_HIDDEN_FILEOPS_DECISION=1`
  for its exact Commands invocation under the interactive lease. Pump messages for one minute while
  the popup is hidden and require the same owned foreground, keyboard focus and pending decision
  generation. Reopen explicitly and require the existing focus, decision and Cancel assertions.
  Archive the extended wait trace with that run. The ordinary case covers immediate hide/reopen.
- Before the persistent menu fixture queues its first root-hover event, require a live process/thread-owned, readable nonempty popup with its expected active root. Queue admission is not dispatch. A scoped UI-thread diagnostic interceptor retains only the pinned audited metadata events in fixed bounded storage, restores its prior sink/borrowed target before storage destruction, and reports retained/dropped/truncated counts. Its callback does not allocate, format, perform I/O or re-enter controls. Capture loss makes absent records inconclusive; instrumented timings include observer overhead and do not qualify production latency. Existing root-switch/closure and mouse-leave-negative assertions and deadlines remain mandatory.
- The inspection-selection reentry fixture MUST establish `Selected` for a current
  visit after forcing a new same-folder refresh, immediately before installing its
  reentrant clear callback. Cached matching rows or an earlier successful settlement
  do not prove readiness for the current enumeration. The callback must still clear
  the model, invalidate the visit and reject the actual queued pre-clear payload.
- Same-name file/folder inspection fixtures MUST inject and validate synthetic twin rows
  synchronously in the current successful enumeration-settlement callback. Retained
  displayed rows and a prior inspection result do not prove that a later refresh has
  settled. Preserve the ambiguity, kind-selection and duplicate-kind assertions.
- A fixture that recreates files outside the provider at a previously visited path MUST invalidate the pane's cached enumeration before asserting the new contents. Reuse `ForceRefreshPaneForCommandSelfTest`, then wait for the expected items; increasing the item wait cannot make a stale snapshot current. Repeated Find fixtures share this setup through `OpenFindWindowFromLocalPaneRoot`.
- Bidirectional tab-traversal cases MUST re-establish and verify the boundary control before testing the opposite-direction wrap; a prior wrap's debug focus snapshot is not by itself proof that native/DxUi traversal state is ready for the next wrap. Focus failures must report the actual logical target, native focus identity, current page/category, and live child-host invariants.
- UI redraw-churn cases MUST first prove that render activity settles and that renders are attributable to invalidations. Their hard cap MUST bound the invalidation source rather than impose a lower fixed render cap that can reject a settled, fully attributable transition under broad-process load.
- A UI selftest that observes producer-side completion before asserting a paint-owned transition or popup placement MUST pump messages and poll the final observable UI state within a scaled bounded deadline. Task completion, window visibility, or the first readable debug snapshot is not proof that auto-collapse, animation, or anchored placement has reached its settled geometry. Before activating a moving control, the test MUST observe stable client-space hit-target geometry across repeated samples and map it to screen coordinates immediately before activation; keeping the resulting popup open cannot make stale click or anchor coordinates authoritative. The wait must remain condition-based and must not be replaced by a fixed delay or timeout inflation. History-dropdown keyboard coverage must obtain both a readable live popup state and a keyboard selection inside its existing scaled three-second poll. Diagnostics may retain the query result separately, but must not accept window visibility or a readable state without keyboard selection as success. Focus/capture/cursor observations remain read-only and do not alter the input sequence, assertions or deadlines. Full-path ancestor coverage checks the ellipsis client rectangle and navigation-window position together before resolving its click; post-click ancestor navigation and popup cleanup remain required.
- A Commands case that closes and reopens a UI Automation-backed window in the same process MUST wait for the old HWND to close, release thread-held UI Automation client/cache objects, pump pending teardown, and reacquire the current window, page, host, and provider identities before the next UIA read or mutation. Reusing a provider, element, page HWND, or child fragment obtained before close is invalid evidence even when Win32 recycles the same numeric HWND.
- Preferences category navigation under broad-process load MUST require repeated stable snapshots of the requested category and ready page surface. The helper must reassert the requested category when queued initialization temporarily restores an earlier selection. Tests that measure category-tree render/invalidation stability MUST settle again after moving focus from the tree to a page control before capturing the protected baseline.
- UIA state-setting helpers used after window recreation MUST be bounded and idempotent: reacquire the current host on every attempt, restore the intended logical/native focus, perform the Value/Toggle/Selection mutation, and report success only after the requested state is observed through the current model or UIA surface. A transport-level success without observed state is not a pass. Do not increase the suite timeout to conceal stale provider identity.
- When a UIA failure appears only after earlier cases in the same Commands process, isolated exact-case success is diagnostic only. Reproduce the failure with its predecessor cluster in one process, repeat that cluster after the repair, then require a green canonical Commands run. The focused cluster and canonical run complement one another; neither may be replaced by timeout inflation or a standalone retry.
- Popup geometry and keyboard-reveal failures retain the original predicate result and report
  its individual conditions, client viewport, client-to-screen origin, full UIA rectangle,
  actual DPI and focus/input state. Do not compare screen-space UIA bounds directly with a
  client-space viewport or treat a later diagnostic query as the original observation.
- Pane-filter prompt accessibility mismatch diagnostics retain the initial and post-read fixture
  snapshots, ValuePattern read HRESULT and element/foreground/focus witnesses. The existing
  equality assertion and wait budget remain unchanged; unexpected text is reported by length.
  Initial and edited reads must succeed before their values can qualify the field; an empty
  default value after a failed UIA read is not evidence of an empty editable field. Additional
  diagnostic identity queries follow the original value capture.
- Waiting Batch Rename test snapshots settle queued preview and target rebuilds, as well as
  active collection/preview work, within the existing 30-second helper deadline when no
  execution is active. Calls that exclude execution keep that behavior; explicit no-wait
  snapshots retain pending-state coverage. Debounce coverage observes pending state before
  pumping, then proves the waiting path publishes the latest preview and enables mode controls.
- Commands dialog failure diagnostics retain original dispatch/snapshot and bounded-wait
  results and label subsequent read-only probes. Editor marker diagnostics format the text
  after the wait has populated it.
- Popup failure-surface recovery uses the guarded, process-filtered desktop observer. Any
  owned foreground transition or unavailable observation/event drain fails the case. Other
  foreground activity remains diagnostic and never grants restoration or waives owned activation.
- ViewerSpace capture failures retain the original capture HRESULT and all probe results before
  querying diagnostic geometry. Record actual window/navigation DPI, monitor and client bounds,
  palette/render context and each probe's bounds, required count and matched count in the native
  failure reason. These observations do not change capture retries or pixel tolerances.
  Keep visible fixture labels deterministic; a nonce used for isolation belongs outside the
  scanned root whose leaf is displayed as breadcrumb text.
- Aggregate File Operations safety and idle-cadence failures include their call-local failing
  witness reasons in native results as well as the trace. Precise diagnostics preserve the
  original assertions, deadlines, input sequence and restoration behavior.
- A Commands case that closes and reopens a UI Automation-backed window in the same process MUST wait for the old HWND to close, release thread-held UI Automation client/cache objects, pump pending teardown, and reacquire the current window, page, host, and provider identities before the next UIA read or mutation. Reusing a provider, element, page HWND, or child fragment obtained before close is invalid evidence even when Win32 recycles the same numeric HWND.
- Preferences category navigation under broad-process load MUST require repeated stable snapshots of the requested category and ready page surface. The helper must reassert the requested category when queued initialization temporarily restores an earlier selection. Tests that measure category-tree render/invalidation stability MUST settle again after moving focus from the tree to a page control before capturing the protected baseline.
- UIA state-setting helpers used after window recreation MUST be bounded and idempotent: reacquire the current host on every attempt, restore the intended logical/native focus, perform the Value/Toggle/Selection mutation, and report success only after the requested state is observed through the current model or UIA surface. A transport-level success without observed state is not a pass. Do not increase the suite timeout to conceal stale provider identity.
- When a UIA failure appears only after earlier cases in the same Commands process, isolated exact-case success is diagnostic only. Reproduce the failure with its predecessor cluster in one process, repeat that cluster after the repair, then require a green canonical Commands run. The focused cluster and canonical run complement one another; neither may be replaced by timeout inflation or a standalone retry.
- The absence of `Tools/test-quarantine.jsonl` is the canonical no-quarantine state; do not keep an empty placeholder ledger. A reviewed temporary quarantine creates that default JSONL file or supplies an explicit file through `Run-AllTests.ps1 -QuarantinePath`, with one JSON object per line. Empty/blank lines in a present ledger are ignored. Every nonblank entry must include `harness`, `name`, `owner`, `opened`, `expires`, `issue`, `root_cause_hypothesis`, and `fix_or_replace_plan`; `opened` and `expires` must use `YYYY-MM-DD`, `expires` must not be in the past, and an entry must not span more than 30 days. Invalid entries and valid active entries both keep `Run-AllTests.ps1` red; quarantine is a blocking repair ledger, not a nonblocking suppression list. Active entries must match a runnable harness adapter name from the current runner plan, and self-test entries must also match that adapter's `--selftest-list-cases` inventory. Matching self-test entries run in a separate repair lane with `--selftest-case=<name>` after the main gate, standalone entries rerun their matching adapter entry, and `run-all-tests-results.json` must preserve `quarantine.repair_attempts`, `repair_attempt_count`, and `repair_reproduced_count`.
- If a self-test process exits early, crashes, or writes only partial artifacts, `Tools/Run-AllTests.ps1` must report the runner failure from the available JSON/trace data instead of failing its own parser.
- If a self-test crashes while a case is in flight, the SEH path must write a partial aggregate `last_run\results.json` that marks that in-flight case with status `crashed`; the runner must treat `crashed` as failure evidence.
- Debug self-test builds expose `--selftest-crash-case=NAME` solely for crash-signal proof. When the exact matching case starts, the harness raises `EXCEPTION_ACCESS_VIOLATION` after recording the in-flight case, so reviewers can verify partial `results.json` preservation without waiting for a real crash.
- Ordinary in-product self-test runs (excluding `--selftest-list-cases`) install the isolated crash-handler store via `CrashHandler::InstallForProbe` under their governed `<TestRoot>\runs\<runId>\artifacts\selftest-crashes\<leaf>` directory so an unexpected fault leaves one minidump + `last_crash.txt` (or `.failure.txt` receipt) with the original fault exit code without mutating `%LOCALAPPDATA%\RedSalamander\Crashes`. Clean non-crashing exits remove the unused leaf folder via `CrashHandler::ReleaseCleanSelfTestDirectory`.
- Debug self-test builds expose `--selftest-flaky-proof-case=NAME` and `--selftest-order-proof-case=NAME` solely for classifier proof. The flaky proof hook fails the named case in suite context and lets exact-case plus shuffle-triage retries pass, proving the runner labels it blocking `FLAKY`. The order proof hook fails the named case in suite/shuffle context and lets exact-case retry pass, proving shuffle triage labels it blocking `REGRESSION` instead of `FLAKY`. Commands, CompareDirectories, and FileOperations must carry explicit classifier proof suite/shuffle context when their seeded/repeated execution plans replay exact case names internally.
- Debug self-test builds expose `--selftest-repeat=N` for repeat-in-process flake reproduction. `N`
  is clamped to `[1, 100]`, suite and aggregate JSON record `repeat_count`, and repeated case rows
  record `repeat_index`. Commands and CompareDirectories repeat through the shared `RunCase` path;
  FileOperations repeats by expanding the selected phase-state run plan and preserving each attempt
  as a distinct `repeat_index` row in aggregate results.
- Debug self-test builds expose `--selftest-shuffle=SEED` for reproducible seeded case-order
  exploration. Commands and CompareDirectories support explicit seeded case ordering through the
  shared `RunCase` path. FileOperations supports explicit seeded phase ordering by expanding the
  selected phase-state run plan into individual phase filters while preserving `Setup` and
  `Cleanup_RestorePluginConfig` rows in aggregate results. Runner forwarding sends shuffle seeds to
  all three in-product suites.
- `--selftest-list-cases` must not overwrite prior run artifacts. List mode must set the shared
  self-test options to `writeJsonSummary=false` before building inventory JSON.
- Fatal-error UI must never block a self-test lane. When `IsRunningAnySelfTest()` is true, `ShowFatalErrorDialog(...)` must append a self-test trace row, write diagnostic output, and return before entering any modal loop; the fatal caller remains responsible for returning a non-zero process exit code. The Monitor's fatal-exception handler follows the same rule on its `--chrome-selftest` and `--monitor-scrollback-selftest` paths: it appends the self-test trace row and returns -1 instead of showing its modal.
- A test process never waits on a dialog. In a Debug build a failed runtime check (a standard `assert`, Debug CRT `_ASSERTE` assertion, or STL range check) otherwise opens the CRT's modal Abort/Retry/Ignore box on the desktop, which holds an unattended run until its watchdog ends it and interrupts whoever is at the desktop. `Tests/TestSupport/TestSupport.Tests.FailureReports.h` (`RouteFailureReportsAwayFromDialogs`, modeled on DxUi's `Tests/Support/FailureReports.h`) directs standard assertions to stderr with `_set_error_mode(_OUT_TO_STDERR)`, clears the CRT's abort message and fault report (`_set_abort_behavior`), adds `SEM_FAILCRITICALERRORS | SEM_NOGPFAULTERRORBOX` to the process error mode and, in a `_DEBUG` build, installs a `_CrtSetReportHookW2` hook that leaves `_CRT_WARN` to the CRT and writes every other report to stderr before `abort()`. The run ends with exit code 3, the code of the dialog's Abort, and with no Windows Error Reporting dialog. FileSystemCurlTests, LocalizationTests, PluginContractTests, ProductUiTests, RedConfigureTests, SettingsSchemaTests, ViewerPETests and ViewerSqliteTests call it first in `wmain`/`main`. PerformanceTests2 calls it first in its `TEST_MODULE_INITIALIZE`. CrashHandlingTests dispatches only its exact `--crash-probe-fixture` child before routing. That child installs the production crash handler in its owned sandbox before raising the expected SEH or CRT fault. The normal CrashHandlingTests entry routes immediately after the child dispatch check. `RedSalamander.exe` (`--selftest`, `--compare-selftest`, `--commands-selftest`, `--fileops-selftest`) call it only in `ENABLE_TESTS` builds and only on those paths, so an interactive Debug run keeps the dialogs a developer can attach a debugger to. The hidden `ProductUiTests.exe --failure-report-self-test` fails a Debug CRT assertion on purpose. The companion `--failure-report-assert-self-test` first checks the explicit stderr mode, then fails a standard assertion when assertions are enabled. Both return exit code 0 in Release. `Tools/Tests/FailureReportRouting.Tests.ps1` runs the supported cases from every built x64 profile (and every ARM64 profile on a native ARM64 host) with a 30-second bound that ends only the exact process it started, and requires exit code 3 with the report in Debug and ASan Debug and exit code 0 in Release; its source contract also requires every test project's entry to route first, so a new test project that omits the call fails the tooling profile. A Debug or ASan Debug test executable runs unattended only with this routing in place.

Plugin debug self-test checks, including Terminal input-routing and lifecycle
contracts, use `Common::DebugSelfTest::Check` so failures reach the inherited stderr
as well as the debugger provider. Its `wstring_view` overload preserves a
non-terminated slice or formatted label by copying only on failure, then invokes
the same synchronous reporter and counter path as the pointer overload.

## Command-Line Safety

- `--selftest-timeout-multiplier=N` accepts only finite numeric values.
- Invalid or non-finite multiplier values are command-line errors.
- Finite values outside `[0.1, 100.0]` are clamped to that range with a diagnostic.
- Scaled nonzero timeouts must remain finite and at least 1 ms.
- In-product self-test waits that gate correctness must express their base budget
  through `SelfTest::ScaleTimeout(...)` or a helper that scales internally before
  creating the deadline. Fixed literal waits are allowed only as short polling
  slices after a scaled deadline has been established.
- PowerShell harnesses that need the `RedSalamander.exe` self-test exit code
  must use `Start-Process -Wait -PassThru` or `System.Diagnostics.Process`
  rather than relying on `$LASTEXITCODE` from direct invocation of the
  GUI-subsystem executable.
- PowerShell/Pester tests that launch build-toolchain child processes must use
  a finite timeout and must capture stdout/stderr to named log files. A hung
  child build must fail the test with those log paths instead of blocking
  `Run-AllTests.ps1 -Suite Full` indefinitely.
- The complete test-enabled solution build owned by `Run-AllTests.ps1 -Suite Full`
  must cap MSBuild at four workers. That build can otherwise fan out enough
  compiler, linker, resource-compiler, and vcpkg applocal child processes for
  unrelated tool processes to fail initialization on an interactive host.
  The artifact-only CI build retains its build-host worker policy.
- Builds and self-tests that use the same normalized repository root,
  configuration, and platform must be serialized for the complete artifact
  lifecycle. Different configurations, platforms, and worktrees use independent
  artifact locks; target, project, and suite labels are diagnostics and must not
  split a shared output profile into separate locks. Production callers must
  always supply both configuration and platform. Same-platform MSBuild phases
  additionally serialize on the configuration-neutral vcpkg dependency lock;
  tests and runner bookkeeping do not hold that shared-dependency lock. See
  `Specs/Build/Build_Toolchain.md` for the authoritative lock and process-evidence
  contract.
- `Tools\Run-AllTests.ps1` executes only the exact normalized
  `.build\<platform>\<configuration>\RedSalamander.exe` covered by its selected
  artifact profile. `-ExePath` is retained as a compatibility spelling for that
  same canonical path; a foreign repository, different profile, or arbitrary
  executable MUST fail before the runner acquires any artifact lock.
- `build.ps1` must never close or kill an independently launched application.
  When a process executable path exactly equals an output the selected build can
  replace, the build aborts with PID, exact path, and available command-line
  diagnostics and asks the operator to close it. A same-name process at another
  path or in another profile/worktree is unrelated and must not block the build.
- `build.ps1`, standalone `Tools\Invoke-SanitizedMsbuild.ps1`, deployment build
  tests, and the complete `Run-AllTests.ps1` lifecycle, including `-SkipBuild`,
  must hold the same per-profile exclusive lock using `FileShare.None`. The test
  lease starts before TestSandbox cleanup and ends after result archival and disk
  audit. Active ownership records PID, process start time, executable path, exact
  lock path, random token, operation, and scope. Balanced nesting is limited to
  the owning managed thread. A direct child may reuse ownership only when the
  synchronous native launcher creates it inside the kill-on-close Job Object,
  restricts inherited handles, and completes the reviewed one-use delegation
  handshake. Delegation setup, temporary child-environment mutation, process
  creation, and restoration share one exception-safe cleanup boundary on both
  PowerShell 7 and Windows PowerShell 5.1.
- Only test-plan entries marked `RequiresInteractiveDesktop` hold the
  session-wide `Local\RedSalamander.InteractiveTestRun.v1` mutex, and only for
  the entry's execution boundary. Foreground, desktop-global UI Automation,
  pointer, clipboard, prompt, and ETW-monitor entries must be marked; Pester and deterministic
  noninteractive script/process entries must remain outside the mutex. A
  quarantine repair attempt inherits the matched plan entry's marker. This
  repair attempt also inherits the stable ID, coverage/outcome policy, artifact
  sets, cache policy, environment inputs, order contract, resource classes, and
  duration key; focusing one case does not create a new ungoverned adapter. This
  serializes desktop-global work across worktrees without blocking unrelated
  builds, sandbox preparation, noninteractive tests, result archival, or cleanup.
  An abandoned mutex may be recovered with a warning, and the three-hour
  acquisition timeout fails explicitly.
- FileOperations process entries MUST hold that desktop lease, including broad
  suites and family/phase/prefix selections: their admission, storage, shutdown
  and UIA witnesses share foreground invariants. The only reviewed lease
  exceptions are `-Suite FileOps` with the exact, case-sensitive
  `DiscoveryScope_LocalDirectApi`, `DiscoveryScope_FolderLiveProgress`, `DiscoveryScope_MultipleFoldersLiveProgress`,
  `FileOps_RepeatDecisionContracts`, `FileOps_ChangeAttributesOutcomes`, `FileOps_CrossVolumeMoveAclCleanup`, `FileOps_CrossVolumeMoveMetadataDenied`, `FileOps_CollectedCollisions`, `FileOps_AlertOverlayUxAccessibility`, `FileOps_ReviewRemediationContracts`, `FileOps_DeferredExitRefusesNewWork`, `FileOps_ClearCompletedScope`,
  `FileOps_PopupIdleCadence`, `FileOps_IdentityInterlockWaiting`,
  `FileOps_CrossRootLocalCopy`, `FileOps_SmallFileCopyCost`,
  `FileOps_SelectionShapeLocal`, `FileOps_SelectionShapeSmb`, `FileOps_SmbExactRenameProvider`,
  `FileOps_SmbCorroboratedRenameProvider`, `FileOps_SmbRecycleRefusal`, `FileOps_SmbMixedMove`, `FileOps_SmbBridgeNestedCopy`, `Delete_NasFileIdInfoUnsupportedByName`, `C0_CurlCommittedMutationResponseLost`, `FileOps_ProviderCapabilityMatrix`,
  `FileOps_RepeatedNonClipboardCopyStorage`, `FileOps_RepeatedNonClipboardMoveStorage`,
  `FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof`, `R0fGraph_FakeGraphReadWriteCreateRenameRecycle`,
  `Phase16_RemoteOneDrivePersonalInlineRename`, `Phase16_RemoteSftpInlineRename`,
  `Delete_IdentityLessPinnedTreeChangedEntry`, `Delete_IdentityLessPinnedTreeArchiveWriter` or
  `Phase7_DeleteItemsNestedRootsWake` case filter and no flaky/order proof injection.
  Their bootstrap and fixtures use direct owned-window/task hooks, real sandbox
  copies and, for progress witnesses, owned HWND WGC capture;
  the Local direct-API and nested-roots Delete witnesses use owned filesystem data, direct callback
  controls and a joined worker;
  the collected-collisions case uses owned Local files and submits decisions directly to native and bridge tasks,
  the identity-less Delete witnesses use owned sandbox data and submit task decisions directly. The archive writer
  also submits and awaits a real parallel Pack in the pinned tree before it releases the Delete;
  the added storage/route witnesses use owned sandbox data and the same activation blocker;
  the corroborated SMB Rename case requires its new name beside the captured source while same-name
  decoys in both owned ancestor directories retain their bytes. The paused case moves the original
  file back to the captured path through a replacement parent. Rename must report a revision
  mismatch before mutation and preserve that file and the decoy in the moved directory. This
  witness uses an owned child of the registered SMB fixture. The exact-ID route has a separate test;
  the Curl reply-loss case runs the owned loopback FTP endpoint through a joined worker with no UI;
  the repeated non-clipboard Copy and Move cases use owned task controls and sandbox files under the activation blocker;
  `FileOps_DeferredExitRefusesNewWork` also compares F7 prompt appearance from a displayed Dummy listing with a delayed direct read of the same parent, then verifies the worker's numbered creation and pane refresh.
  The Commands provider-name source guard checks the displayed-listing comparison, the worker's provider collision-key lookup and the provider-joined path used for admission and retries;
  the Copy-only Move witness uses an owned provider and synthetic task decisions under the same blocker;
  `R0fGraph_FakeGraphReadWriteCreateRenameRecycle` uses a loopback Graph fixture and an owned pane;
  `Phase16_RemoteOneDrivePersonalInlineRename` uses saved sign-in and a fresh test-only fixture child, with exact file and folder Rename, case-only spelling, occupied-name refusal, and Recycle verification;
  `Phase16_RemoteSftpInlineRename` requires saved sign-in and the approved existing SFTP test folder.
  It creates one fresh child and verifies occupied-name refusal and scheduled file, case-only and
  folder Rename from Inline F2 admission. The same live provider disables both scheduled command
  commands. Direct Batch Rename and Change Case must warn before any dialog. The subsequent
  Inline Rename verifies the source and occupant bytes. Cleanup verifies each generated payload
  and removes only the named fixture entries nonrecursively.
  `FileOps_SmbRecycleRefusal` runs the SMB-only selection and a mixed selection with a file in the marked Local
  sandbox. Each run uses a fresh child of `path.smb.primary`. The guarded Local Shell route reports a known
  non-commit on the share, offers one item-specific permanent-delete decision on the independently probed exact or
  by-name route, and retains the same bytes after Skip. The mixed selection verifies the Local result independently
  and requires exactly one recycled test item to be purged. SMB cleanup verifies the file contents and removes only
  that file and its empty parent. A missing or unreachable registration is an environment skip.
  `FileOps_SmbMixedMove` uses one fresh child of `path.smb.primary` and the marked Local sandbox.
  When the SMB source opens without exact identity, it verifies the provider's corroborated source
  facts before admission. The case moves a Native Local item and a Managed SMB item into Local
  storage, then a Native SMB item and the already published Local item into the same SMB share.
  Each task requires one Managed stage, matching destination payloads, and proof of both source
  removals. Cleanup verifies both SMB outputs and removes only those files and the empty fixture
  directories. The metric identifies the destination and, for the Local destination, the SMB
  source authority. Set `REDSALAMANDER_SELFTEST_VERIFIED_SMB_ROOT` to the canonical UNC path
  registered as `path.smb.primary` after confirming the direct NAS export is backed by separate
  storage. With that attestation and a marked C: sandbox, the case also answers real mixed Move
  conflict cards under the activation blocker.
  Unregistered and stale registrations withhold Delete source. Replacing the NAS occupant with the
  same size and last-write time invalidates the accepted action. A reachable loopback SMB alias of
  the same C: file withholds Delete source even with a matching registration and preserves both
  views. The verified NAS case checks one source-only Recycle, zero published stages, unchanged
  destination bytes and the typed source-removal receipt, then purges the recycled test item.
  The log identifies unavailable C: or loopback prerequisites.
  The exact FileOps_SmbBridgeNestedCopy case uses a fresh child of the registered NTFS loopback
  subtree with independent backing-path reads. It compares exact file and directory IDs and
  checks the directory pin, verifies that 64 independent files publish before the first Replace
  question, and swaps the target for a different file of the same size and last-write time.
  The card must report the failed replacement alongside the 64 completed copies, with the
  sources and substitute intact, the old occupant parked, and no stage remnants. An unchanged-target control
  must complete all 65 copies without stage remnants.
  With `REDSALAMANDER_FILEOPS_COMPARE_SMB_COLLECTION=1`, the Native direct-child collision
  uses collection. A separate Native Copy makes the same conflict deeper in the tree. Require
  one inline question for the exact path, zero queued or deferred conflicts, and zero Bridge
  enumerations and stages. After Replace, read back every source and destination and verify
  the terminal counts and absence of private artifacts.
  `Delete_NasFileIdInfoUnsupportedByName` uses an exclusive child of `path.smb.primary` and
  directly answers the Permanent Delete task's corroborated consent under an activation blocker. It
  measures the admission-to-question and answer-to-terminal intervals and checks both the exact
  refusal status and surviving paths after metadata, membership or kind changes.
  The provider capability matrix uses private providers, owned data and direct task controls.
  its managed cleanup witness checks Retry for sharing, access and disk-full failures and verifies that a path-length failure offers Skip and Cancel;
  the exact cadence case uses a private nonactivating popup and preserves its existing
  foreground-preservation observations without acquiring foreground. It submits two independent Local Copies,
  holds them after publication and projects an owned credential wait on one. It checks that the other Copy remains
  active, the popup returns to its 100 ms cadence after bounded card motion, and both workers retire after release;
  the deferred-exit case uses the activation blocker, direct command dispatch and message-only close targets;
  they require no foreground ownership transfer, UIA, clipboard or pointer input. Casing
  near-misses, wildcards, multiple-case filters and unknown names fail closed to
  the existing lease. This does not grant activation. Keep
  `--selftest-no-activate` for FileOperations except the exact, case-insensitive
  `FileOps_VisualGalleryInteraction` opt-in. Quarantine and repair inherit the
  matched entry's lease marker; do not broaden these reviewed exceptions into a
  duplicate runner-side native registry or treat a literal `*` suffix as an opt-in.
  Noninteractive planning and execution MUST accept an empty pending list,
  report `PENDING_INTERACTIVE (0)` and retain every admitted entry.
- Desktop serialization and permission to take foreground activation are
  separate contracts. Every GUI-capable plan entry must explicitly select one
  activation class. Focus-independent coverage runs with the shared
  `RedSalamander::TestSupport::ScopedWindowActivationBlocker` held on its UI
  thread; the guard adds `WS_EX_NOACTIVATE` to newly created top-level windows
  and rejects CBT activation/focus transfers. Application foreground requests use
  `Common::RequestForegroundWindow`, which declines them before entering User32
  while this guard is held. This does not change logical control focus, text-input
  initialization or the independent observer's strict transient-event checks.
  Focus-sensitive coverage runs
  without that guard and must be marked `RequiresInteractiveDesktop`. A new GUI
  suite/case must not inherit an implicit activation default.
- The governed no-activation set is CompareDirectories, FileOperations, DxUi
  suites other than Menu and NativeTextInput, the ViewerPE noninteractive
  group, the ViewerSqlite noninteractive group, and the Monitor chrome selftest.
  The governed activation-required set is the broad Commands suite, DxUi Menu
  and NativeTextInput, ViewerPE keyboard/combo/prompt cases, and ViewerSqlite
  tab traversal. DxUi Accessibility also retains desktop serialization for its
  process-global UI Automation work but runs with no activation. Monitor ETW
  latency retains serialization for desktop-global ETW measurement while its
  window remains `WS_EX_NOACTIVATE` and is shown with `SW_SHOWNOACTIVATE`.
- Activation-required suites MUST reuse `Tests/TestSupport/TestSupport.Tests.DirectedSelfTestInputWarning.h`,
  the shared version of the existing Commands warning, inside the runner's
  interactive desktop lease (including repair attempts). Show one large,
  DPI-scaled, non-activating, click-through warning three seconds before input
  begins; keep it visible until the foreground suite or isolated native case
  ends. Center it on the owned test app/dialog, clamped to that monitor's work
  area; before an app window exists, use the primary work area. The text names
  both keyboard and mouse and states when input can resume. Nested directed-input
  guards borrow the suite warning. Do not add a second runner or test-family
  warning implementation. Failure to show the required surface fails execution
  before its input assertions. No-activation lanes and case listing remain silent.
  The Commands process starts its warning before startup can activate the app;
  its suite and input probes borrow that process-lifetime surface.
  Commands isolation excludes only the exact live, helper-owned warning HWND
  from product-window cleanup; unrelated STATIC/tool windows are not exempt.
  Its case boundary reuses `TryActivateOwnedWindow` for the notified foreground handoff,
  requires the exact owned root as foreground before case work and after input settling,
  and retains the previous/new HWND and process witness when a handoff was needed.
  An unsuccessful handoff fails the case; an ignored `SetForegroundWindow` result cannot
  establish keyboard/capture ownership. The exact static documentation capture bypass remains unchanged.
  The case failure summary itself retains the admission stage, Win32 error, held key and sent-input count,
  alongside the foreground/target HWND and process witness. A separate trace is insufficient when artifact
  upload is unavailable; missing foreground admission never becomes executed case coverage.
  When ordinary foreground requests are refused, the same warned helper may use a temporary
  registered Alt+F24 hotkey on the owned warning's UI thread to obtain foreground permission. Refuse
  before input when the no-activation guard is active, the target is unowned, a modifier/key
  is held or the registration is unavailable. Never attach a foreign input queue or change
  system foreground-lock settings through policy APIs. Send the chord's key-down prefix alone,
  dispatch the real hotkey through the owned window procedure, and release both keys in reverse
  order after the handler's activation attempt. Do not batch key-up
  before that dispatch: it can return input to the previous foreground process before the handoff.
  Every exit after accepted key-down must release the keys actually inserted, including partial
  insertion, timeout and failed activation. A partial release retries only the remaining owned key-ups;
  failed key-release injection fails admission and retains a scoped final cleanup attempt.
  Retire the registration and leave both synthetic keys released without a native menu side effect;
  the bounded handshake counts within the existing focus-acquisition budget.
  Terminal/preview retirement retains its separate deadline; deduct only the handshake's
  elapsed time when beginning the later 1.5-second focus wait.
  The native `cmd_selftest_foreground_admission_hotkey_contract` exercises the forced handshake, exact
  foreground proof, repeated registration cleanup and refusal controls. Its independent dispatch
  witness must observe Alt and F24 still depressed before forwarding to the activation handler, in addition
  to proving the exact original window procedure and properties restored. Actual key release remains
  a separate postcondition. The handshake deadline stays 500 ms. Diagnostics retain the actual
  SetForegroundWindow BOOL; its refusal has no documented GetLastError contract.
  `cmd_pane_navigationView_keyboard_menu_stationary_pointer_retains_selection` creates a
  keyboard-opened menu, selects its last row before any message pump, and sends a stationary
  pointer event over that popup. It must retain keyboard selection; a subsequent real movement
  must still hand selection to the pointer. Escape, owned-popup teardown and cursor restoration
  remain required. The fixture does not relax the original history-navigation case.
  A refused foreground acquisition MUST immediately end that interaction path after recording
  failure. Do not continue into cursor movement, keyboard input or owned UIA invocation merely
  because the failure is already recorded; restore the fixture through its existing scope guards.
- Commands remains activation-required as one broad-process contract: the
  mandatory pre-case isolation boundary reactivates the main window and proves
  stable FolderView focus before every dispatched case. It may be split only by
  introducing reviewed per-case interaction metadata without weakening that
  isolation proof.
- Script-launched build and test process trees must use a kill-on-close Job
  Object. The job also sets `JOB_OBJECT_LIMIT_DIE_ON_UNHANDLED_EXCEPTION`, which
  applies `SEM_NOGPFAULTERRORBOX` to every process of the job: a contained process
  that crashes ends with its exception code instead of holding the run on a
  Windows Error Reporting dialog. (It also means Windows Error Reporting keeps no
  local dump of a contained crash; the product's own crash handler still writes
  its dump.) Automatic termination is limited to descendants launched and contained
  by the current operation. Residual `MSBuild.exe`, `cl.exe`, or `link.exe`
  processes block only when boundary-aware command-line evidence names both this
  repository and the same profile output/intermediate path or matching MSBuild
  properties. A process name alone, an ambiguous path substring, or another
  profile/worktree is insufficient. Failure to enumerate process metadata is a
  blocking diagnostic, not permission to kill or guess.
- A non-empty abandoned lock or stale authenticated owner record contaminates
  only its configuration/platform profile. Tests, direct MSBuild, clean-only
  builds, incremental builds, and targeted rebuilds remain blocked for that
  profile. Only a successful serialized full-solution `build.ps1 -Rebuild` for
  the same configuration and platform clears its marker; clearing or repairing
  one profile must not affect another. The platform-shared vcpkg marker is
  configuration-neutral and clears only after a successful full-solution rebuild
  for that platform. Source/build inputs must not be edited
  while an operation that consumes them is active.

## Self-Test Roots and UI Navigation

- `REDSALAMANDER_TEST_ROOT` is the runner-owned sandbox base for all harnesses and
  must equal exact `X:\RedSalamander.Perf` on a fixed local drive. Relative paths,
  UNC paths, descendants, alternate names, and repository-local fallbacks are
  invalid. The runner also supplies `REDSALAMANDER_TEST_RUN_ID`, and native self-tests resolve their
  artifact root as
  `REDSALAMANDER_TEST_ROOT\runs\<runId>\artifacts\selftest`. The legacy
  `REDSALAMANDER_SELFTEST_ROOT` variable is compatibility-only for deliberate
  override launches, including the reviewed quarantine repair lane; normal
  runner execution clears inherited values before child tests start.
- First initialization requires `-AllowExternalTestRoot`; subsequent use requires
  the exact ownership marker. Filesystem-specific tests inspect the selected
  volume and skip when its capability is absent; the root contract itself is not
  restricted to NTFS. New evidence must not use unique drive-root siblings,
  source/worktree roots, process temp, LocalAppData, or historical `RSPerf` paths.
- The ReFS index probe/query case uses only its acquired Compare Directories sandbox. It probes that
  sandbox's filesystem before creating the file corpus and records `Selected authorized test sandbox is not
  on ReFS.` when unsuitable. Discovering another fixed ReFS volume never authorizes writing there, and the
  case must not create a drive-root `RedSalamanderSelfTest` sibling. Native ReFS execution and a non-ReFS
  skip are distinct coverage outcomes.
- In-product self-test scratch roots are not artifact roots. Use
  `SelfTest::AcquireTestSandbox(suite, caseName)` for temporary files and
  directories that a case creates while it runs. The helper creates
  `REDSALAMANDER_TEST_ROOT\runs\<runId>\scratch\<suite>\<case>\` for normal
  runner execution and logs the acquired root in the shared self-test trace.
- Shared self-test filesystem helpers must preserve extended-length Windows path
  semantics for directory creation, binary fixture writes, existence probes,
  trace-file creation, and recursive cleanup. A case that deliberately creates a
  path beyond `MAX_PATH` must not fail first in generic fixture setup or cleanup;
  the product API named by the case must be the component under test.
- Self-test fixture directory and file names should keep on-disk path segments
  concise. Worktree-local absolute roots can already be long; tests should use
  variables, comments, and assertion text for readability rather than embedding
  long descriptive names into temporary filesystem paths.
- Adversarial filename fixtures that claim near-maximum filename coverage must
  budget for the full absolute self-test temp root plus every generated
  subdirectory before choosing the file-name component length. A component that
  is individually legal can still break the test when the total path exceeds the
  active Windows path budget.
- Column, grid, or viewport fixtures that depend on row counts must derive those
  counts from the same visible UI mode they assert. Horizontal scrollbars,
  display mode, DPI, and density can change the pane's visible height; a
  no-scroll probe row count is not enough evidence for a scrolled fixture.
- Commands UI tests that call `FolderWindow::SetFolderPath(...)` must wait for
  the requested pane path to settle before dispatching commands that consume
  the current pane roots.
- Commands UI tests that clear pane visibility/filter state and then navigate
  to a fixture folder must not let the reset refresh an old pane path race the
  fixture enumeration. Clear state without refreshing, or perform the reset
  after the fixture path is active and wait for the resulting enumeration/debug
  state before asserting empty, filtered, or watermark UI.
- Empty-folder and filter-watermark self-tests must also clear pane operation
  alerts, explicit empty-state messages, and background watermarks before
  asserting the built-in empty-folder placeholder. These surfaces intentionally
  outlive some folder navigation paths, so visibility/filter reset alone is not
  enough isolation evidence.
- Commands GUI self-tests that validate pointer clicks, keyboard focus, or
  live DxUi traversal must run in a foreground-capable desktop session. Hidden
  or background launches are not valid evidence for those cases because they
  can change focus routing, pane activation, and pointer targeting.
- Commands GUI self-tests that validate product routes based on
  `WindowFromPoint` or screen-coordinate hit testing must first bring the
  target dialog/window to the foreground/top of the z-order and verify the
  target point belongs to that window's root before sending synthetic wheel or
  pointer messages.
- Commands GUI self-tests must prefer UIA providers, retained debug hooks,
  message-pumped helpers, and direct target-window messages over desktop-global
  input. Any remaining `SetCursorPos`, `SendInput`, or global keyboard path
  must be justified by a product contract that samples real desktop input, must
  use the canonical shared `Tests/TestSupport/TestSupport.Tests.DirectedSelfTestInputWarning.h`
  for the movement/input window, and must restore the previous cursor/focus
  state on every exit path before the case returns. Test-family-local warning
  implementations are forbidden because they can drift in visibility, timing,
  and resource ownership.
- Commands GUI self-tests that observe DxUi popup menus must scope popup lookup
  and dismissal to the owning window when possible. A visible popup from another
  owner is not valid evidence for the current menu, and stale owned popups must
  be dismissed before opening a new popup for hover, keyboard, or paint-debug
  assertions.
- Commands GUI self-tests that navigate a native-menu-backed DxUi popup must
  resolve dynamic target indices after the root menu's initialization callback
  has completed. Directed foreground input must first reactivate the owning main
  window, and a navigation failure must report the refreshed target, observed
  keyboard/hover state, popup validity, and per-message delivery results.
- Commands GUI self-tests that mutate persisted or runtime settings, such as
  Connection Manager profiles, must snapshot and restore the touched settings
  before the case returns. Full-order keyboard or focus traversal coverage must
  seed deterministic data and must not depend on rows, profiles, or selection
  state left behind by earlier cases.
- A selftest that mutates fields in an optional settings block must materialize
  that block immediately before the mutation and restore its prior state when
  the fixture requires isolation. It must not use `optional::operator->` merely
  because an earlier case or retired persisted field used to keep the block
  engaged. The retired File Operations pre-calculation fields are not a reason
  to assume `Settings::fileOperations` is authoritative or permanently present.
- Every default File Operations phase other than setup/cleanup must belong to at least one
  dispatched child family. The family table enforces this coverage at compile time; a focused
  phase pass does not establish that the broad runner executes it. An omitted phase is an
  unexpected, forbidden skip, never a capability waiver. Existing families may overlap.
- Every File Operations family must cancel and drain its test-owned operations before restoring
  provider configuration or deleting scratch, including when an assertion fails. Release injected
  worker barriers first, then use the shared bounded message pump so completion notifications can
  reap the tasks. A failed drain is a cleanup failure; preserve configuration and scratch and stop
  the remaining same-process families even without fail-fast. Never label an undrained cleanup as
  passed. `Phase5_CleanupDrainsOutstandingTasks` proves cancellation of paused active and queued
  work, both completion receipts, and a successful intact copy after their interlocks are released.
  `Start now` coverage must distinguish the selected task's scheduling gate from its worker-owned
  waiting presentation: clearing the gate does not bypass a mutation interlock. Check that other
  queued tasks and the global mode are unchanged and require subsequent entry/completion.
  The queued-destination journey uses the real task menu and raw UIA Invoke, observes callback
  completion on later harness ticks, and checks the admitted transfer destination as well as the
  displayed task folder. Escape must preserve both. A captured selection delivered after actual
  worker entry must not change them; scheduler release alone is not proof of task start. Temporary
  history and its pruned filter settings are restored synchronously after menu creation. This
  remains nonactivating and uses only the owned popup; no nested test pump or desktop input.
- File Operations discovery coverage must prove one traversal feeds bounded execution and that a
  safe mutation may begin before traversal closure. `Phase5_DiscoverySingleTraversal` covers
  authoritative closure and the 256-record queue ceiling; `Fairstream_DiscoveryAheadOverlapsTransfer`
  proves mutation-before-close with exact discovered bytes/files; `Phase5_DiscoveryCancelLatencyLocal`
  proves bounded cancellation; `Phase5_DiscoverySkipContinues` proves the one-way mode switch on a
  Local traversal that is still producing (a provider that holds its whole plan, such as Dummy, closes
  before its first byte and leaves nothing to skip), including the <= 50 ms reservation-release
  witness and the unchanged queued neighbor. The historical
  `Phase5_SwitchParallelToWaitDuringDiscovery` case holds two qualified independent Local file
  transfers inside real I/O, then proves one is quiet for 500 ms under Queue mode; its paired
  `Phase5_SwitchWaitToParallelResume` case proves progress resumes after Parallel is restored.
  Popup/source-contract coverage must keep task, aggregate, compact-row, and taskbar progress plus ETA
  indeterminate while discovery is open and expose `Counting while working` after Skip. Tests must not
  restore retired pre-calculation threads, settings, callbacks, or `Calculating` task state.
- `FileOpsFamily_R4A19DiscoveryBaseline` owns the observation-fact, provider-control, and
  independent-volume fixtures. The independent-volume control explicitly selects Parallel admission
  before starting either operation and restores the exact previous Queue/Parallel mode on normal,
  failed and cancelled phase exit. It changes only future-task admission, reschedules no live task
  and persists no preference. Each volume task selects four regular files with missing destination
  leaves and must have a qualified new-file data admission; both admissions must be active during
  the observed overlap. The fixture temporarily ensures at least eight shared file permits and restores
  the previous limit after worker quiet. Alternate-volume cleanup preserves the approved sandbox root
  and its ownership marker and prunes only empty, reparse-free run parents; the case verifies the
  root and marker remain valid after cleanup. It does not claim recursive directory discovery, which the
  separate wide-tree and multiple-folder cases cover. Overlapping progress, exact byte/file checks, the 1.35-times-isolated
  throughput gate and the 30-second ceiling remain required. On failure or timeout, a once-per-case scalar
  admission witness reports wait and overlap classifications
  without retaining paths or object authority; the witness reports its own capture cost within the timed interval.
  Its Local Copy and permanent-Delete phases must recreate bounded unique children beneath the acquired File Operations sandbox, set and restore the Local provider
  configuration, wait for typed task completion, verify exact bytes/files and destination/source
  state, and require the discovery service facts described in the performance specification. The
  Delete phase must also prove exactly one selected-root open-discovery mutation and zero provider
  progress callbacks; it must not manufacture a callback to satisfy the metric. The provider phase
  must rebuild a delayed/speed-limited Dummy tree and prove its direct route closes on the exact
  subtree before the first byte moves, create one test-only fake-MTP instance with ordinary
  representable child names, prove exact payloads and single-session serialization, and cancel while
  its transfer is live (its one-listing source has closed discovery by then since I35 S2). The fixed-volume phase may run only
  when both C and D File Operations roots carry the ownership marker; it must compare isolated and
  concurrent copies and prove progress overlap. All provider configuration, fake-module lifetime,
  unique local children, and both volume roots are restored or removed through ordinary cleanup even
  after failure. A missing/unmarked alternate fixed volume is a recorded blocker, never a synthetic
  substitute or skip-green result.
- `cmd_pane_batchRename_collision_name_index_memory_gate` must build 65,536 destination names of
  240 UTF-16 units, prove case-folded and exact provider-key lookup semantics, and keep the retained
  collision-name index at or below 64 MiB without retaining a second raw-name set.
- Local permanent recursive Delete coverage must prove the same traversal supplies exact discovered
  and completed bytes, begins deletion before traversal closure, never retains more than one
  256-child mutation batch, and converges under Continue on error without repeatedly rediscovering a
  locked child. `Phase6_DeleteBytesMeaningful`, `Phase7_ParallelDeleteKnobs`, and
  `Fairstream_ParallelDeleteContinuesPastLockedChild` own those executable rows. The Commands source
  contract forbids restoring `FlattenDeleteDirectoryTree` or its 200,000-entry preflight pass.
- `Phase8_PerItemOrchestration` must prove that multiple selected Local leaf files contribute exact
  discovery bytes before their respective publications and that the task aggregate equals completed
  bytes at closure. Popup smoke coverage depends on that real leaf-discovery stream; it must not use
  a fabricated total merely to keep the card visible.
- File Operations identity coverage must exercise the host binding abstraction
  and the provider implementation together. The deterministic matrix includes
  local regular-file binding, hard-link equality, replacement-at-the-same-path,
  disappearance, no-follow junction identity, unsupported-provider results,
  malformed-success contract violations, object-ID/`IsSameObject` cross-checking,
  direct same-object versus hard-link alias, same-folder Move, destination-inside-source,
  destination junction ancestry, and source/destination swaps at final revalidation.
  The Fairstream alias case must prove the task is admitted without a filesystem preflight and is
  then stopped by the just-in-time no-follow guard before any aliased child is published. Path text,
  timestamps, size, and other basic metadata are never accepted as identity evidence in those cases.
- The Commands typed contract check reads the default `RenamePlan::origin` value. The
  capability matrix exercises admission of an otherwise shaped plan with the unspecified
  origin and requires its rejection. The same matrix checks that FTP, SFTP and SCP
  advertise both slash and backslash with slash preferred. IMAP keeps its slash-only
  path contract.
- File Operations interlock coverage must prove the complete `ReadSource`/`WriteSource`/
  `PublishDestination` conflict matrix, classify Copy and Copy-only sources as reads and their
  destination as publication, permit only read/read overlap, and retain the existing exact
  endpoint/path-profile/authority-chain overlap checks for every pair containing a writer or
  publisher. The metric/source contract must keep role counts bounded per task rather than per
  descendant. `FileOps_ProviderCapabilityMatrix` must additionally prepare a 256-item local sibling
  selection, require exactly 256 read scopes plus 256 final-leaf publication scopes, count unique
  retained authority nodes across interned chains, and keep them within the selected-item count plus
  a small shared-ancestor allowance and the 1,024-node path-depth bound. Missing leaves retain an
  exact existing-ancestor anchor plus normalized suffix; same/ancestor suffixes overlap, distinct
  siblings do not, Indeterminate/contract failures reject before mutation, and Unsupported identity
  uses a conservative domain scope. The same case must compare two 256-scope sets of disjoint
  publication leaves, require a nonzero probe count below the 65,536 Cartesian bound without a false
  overlap, and emit the canonical `FileOps.Interlock.CheckUs`, `ScopeComparisons`, and
  `ActiveCandidates` evidence for that scan in test-enabled x64 Release. Separate conservative-scope
  coverage must prove the exact Cartesian fallback remains fail-safe.
- File Operations mutation-truth coverage must deterministically inject post-`CREATE_NEW`
  `FileIdInfo` Unsupported, all-zero file ID, rename/delete committed-but-reported-failed,
  publication failure, and owned-stage abort Unknown. The Local provider proof must show retained
  creation-handle authority still opens/aborts the exact stage and that zero IDs are never compared.
  `FileOps_ProviderCapabilityMatrix` and `Floodgate_LocalCopyOverwriteIsStaged` must prove final
  `NotPublished`, source `Retained`, item `Indeterminate`/996, independent stage `Unknown`, preserved
  original destination bytes, and one explicitly cleaned test artifact. Cleanup of that exact
  fixture-owned artifact uses a bounded retry because Windows can keep a successfully deleted name
  visible briefly while the exact path is already non-addressable. Final residue means an
  addressable stage path: an enumeration-only name whose exact `GetFileAttributesW` probe returns
  `ERROR_FILE_NOT_FOUND` or `ERROR_PATH_NOT_FOUND` is a delete-pending ghost, while every other
  probe/enumeration error and every addressable matching path remains a hard failure. Every fixture
  clears its environment hooks.
- Typed-result coverage must enforce one terminal store for retry-loop Cancel, Keep Both failure,
  requalification failure, TraversalLimit, verification/Continue-on-error, Skip, and stage cleanup.
  A later branch may not rewrite Published to NotPublished or lose a supplied bridge publication
  state. A cancellation or later failure after a committed publication must retain Published while
  reporting Canceled or Failed; mutation commitment alone cannot force Completed.
- The dense result reducer fixture simulates scheduled Rename handoff after read-only preflight. Its
  task-wide mutation gate makes missing post-handoff receipts conservative. The real scheduled
  Rename cancellation case verifies the untouched rows before handoff.
- `FileOps_PerItemCancelUndispatchedRoots` must prove its dispatch and completion preconditions
  from the live result builders under their existing mutex, never from destination bytes or a
  timed settle. For both actual Local Copy and Move, its serial control must observe two immutable
  Completed/S_OK prefix receipts before canceling at the next root's conflict. Its two-worker
  control starts at two destination blockers and must observe both roots MutationPossible while
  every later root remains Preparing. Keep task borrows and result locks inside one synchronous
  observation; never hold either across a message pump. Both controls must verify exact final
  storage axes, untouched-root statuses, retained-source lists, unknown counts and summary policy.
  The serial control keeps `Canceled: 2 of 8 copied/moved`; the parallel control has no publication
  or completed prefix and retains ordinary cancellation, not a partial-completion count string.
- Recycle escalation coverage must prove that a successful exact permanent delete replaces the stale
  Recycle failure for item completion, while retaining the original Recycle HRESULT only as historical
  prompt context. A Local recursive permanent-delete partial child failure must retain the selected
  root as a known non-commit even when already-admitted children were removed.
- Queued Local directory Delete coverage must prove that its metadata identity witness does not
  block predecessor publication, that a queued root replacement refuses before walking either tree,
  and that partial strict acquisition releases earlier leases. After readiness is frozen, deferred
  confirmation must publish its exact task consent receipt without changing the active interlock.
  Confirmed directories and regular files retain strict pathname pins; releasing the directory lease
  must precede successor admission. Both directions of overlapping directory Delete admission must
  reject stale concurrent consent, including read-source overlaps, without serializing disjoint scopes.
  The optional pin handoff must reject an outstanding metadata read without retiring the witness,
  preserve immutable identity after successful retirement, reject unrelated objects and mixed grants,
  and permit legacy directory disposition/name recreation while this task's old snapshot remains alive.
  A reserved directory remains in monotonic `PreparingExecution` before entering mutation; the popup
  shows Preparing outside the question and Waiting for decision while the confirmation is active.
  Combining an identity-Unsupported metadata observation with a denied strict Delete open must
  fail preparation with the source intact and no by-name authority or consent route.
- Synthetic File Operations producer fixtures clean up every exact task ID they create, on success
  and failure, so the following idle-state witness never inherits their completion summaries.
  Waiting-card captures use `ScopedNonActivatingDesktopObserver` to reject process-owned activation
  while allowing unrelated desktop activity; capacity and identity waits retain eligible queue-order
  controls while suppressing unsafe Start now actions.
- The copy-merge popup fixture must inspect the live actionable conflict card before accepting its
  decision: `Waiting for your decision` and question/context are visible and unclipped, semantic
  prompt regions precede actions, loading is false, discovery/transfer indicators are absent, and
  the last-note region fits. Pure presentation coverage separately exercises metadata loading and
  open-discovery/aggregate cohort rebasing.
- Provider-path destination coverage must prove that ordinary transfers derive the leaf with the
  source path profile, join it with the destination profile, and preserve explicit mappings exactly.
  Execution and completion/cache/refresh consumers must use the same plan-owned resolver; source
  contracts reject a return to `std::filesystem` destination reconstruction or separator guessing.
- The cross-filesystem publication fixture must inject cryptographic stage-name entropy failure and
  prove failure before the first exclusive-writer call. PID, thread ID, clock, and counter fallback
  names are forbidden. Copy and Copy-only must share mandatory transferred-byte and committed-size
  validation; optional content verification remains plan-controlled and cannot authorize cleanup.
- `FileOps_ProviderCapabilityMatrix` holds an existing writer open on a Managed Move source and
  answers the sharing-violation question with Skip. It checks the finalized Skip result, retained
  source bytes, and absence of a destination or stage. The matrix also exercises Managed cleanup known-noncommit outcomes for
  sharing violation, access denied, path too long, and disk full with both Retry and Skip. Retry
  must issue only a second `DeleteIfUnchanged`; Skip must preserve the already-published bytes and
  source. Unknown outcome must remain one-shot and indeterminate. Source contracts must source-classify
  cleanup `ACCESS_DENIED` and forbid the retired host pathname/whole-tree cleanup walker.
- `Phase9_ConflictPrompt_KeepBothNestedCacheEligibility` must prove a cached top-level Keep Both
  grant never auto-applies to a descendant collision, while the descendant prompt still offers its
  own explicit Keep Both choice. Choosing Skip must retain the affected source ancestry without a
  second cleanup prompt. Cover Copy and Move with concurrency 1 and 2. Wait for the actual nested
  pause handshake, never the still-visible priming prompt. Only serial execution requires the
  earlier sibling to have committed before that pause; parallel workers may finish in either order.
  Release the pause without waiting for another callback (the provider serializes callbacks), then
  verify the sibling's bytes, disposition, two-prompt count and absence of a renamed root after task
  completion. Record `FileOps.SelfTest.KeepBothSiblingOrder` with concurrency and the observed sibling
  state; repeated runs must not turn scheduling order into a correctness requirement.
- `FileOps_ConflictMessageText` must cover common Windows failure codes and identity refusal
  categories in fr-FR and en-US through the shared question, announcement, Issues formatter and
  completed-note paths, including legacy rows without typed prompt facts. Known resources must beat cached OS text; unfamiliar provider codes must
  preserve a supplied trimmed explanation. Production completed-card snapshots must retain the
  original HRESULT, specific typed-note priority, partial/cancel semantics and live-language text.
  The real same-object worker fixture must show a same-item explanation instead of a syntax error.
  Resource-producer live Issues/note checks belong to this focused message case so storage-fixture
  failures cannot prevent their independent execution. Empty-directory Copy inventory failures name
  the unexpected or missing entry count; ACL-restoration failures record the API result and original
  versus restored control, revision and descriptor lengths without weakening the exact restore check.
  Directory inventory uses the existing extended-path helper, including the `FindFirst` search
  suffix at the legacy path limit. The ACL fixture reapplies its own existing DACL/protection once
  on its newly created private directory, then captures the immutable pre-denial descriptor. This
  establishes [Windows' automatic inheritance model](https://learn.microsoft.com/en-us/windows/win32/secauthz/automatic-propagation-of-inheritable-aces)
  before the snapshot; the final check still compares every original descriptor/control byte and
  grants no additional rights or privileges.
  The synthetic Stopping presentation fixture explicitly declares its known byte total; a separate
  size-unknown control must retain no percentage, transfer marquee, aggregate byte total or ETA.
- Typed conflict coverage must prove that file/file, read-only file/file, file/directory,
  directory/file, and exact destination-link collisions expose distinct action sets; Overwrite is
  absent for mismatches and links. A Local junction destination must carry a Junction-scoped
  Apply-to-all key and expose explicit Skip All, while a different source/destination kind pair or
  link kind cannot consume that cached decision.
- Phase 3 exact-receipt coverage must prove that Local Copy and Native Move Overwrite consume one
  retained destination authority, a selected-root Replace link receipt cannot overwrite a later
  colliding child, and a raced replacement object is never mutated. A provider without executable
  object binding must omit Overwrite/Replace actions while retaining non-destructive top-level Keep
  Both where supported. Folder-on-file and file-on-folder both remain typed mismatches.
- Deferred in-tree semantic-link publication that cannot map its retained target must enter the
  `TargetConflict` row, expose no mutation grant, and retain the source link plus dependent source
  ancestry after Skip. Coverage must separately exercise outside-root preservation, successful
  inside-root mapping, and an inside-root-unmappable sparse transform; the third case must never be
  reported as outside-root or publish source-root target spelling.
- Reparse-kind coverage must exercise at least one name-surrogate link and one known non-name-
  surrogate WOF/cloud/dedup-style object through Native qualification, bridge destination ensure,
  overwrite policy, and prompt refinement. Only the name surrogate may expose Replace link; unknown
  kind is non-destructive and one-shot.
- Permanent Delete replacement coverage must pause after confirmation/interlock binding, replace the
  pathname, and prove the substitute is preserved. Local must consume retained exact authority through
  `DeleteIfUnchanged`; unsupported unbound providers must fail before mutation. Recycle bulk behavior
  remains a separate shell-owned fixture.
- Permanent Delete Retry-cap coverage must inject two known non-commits at the retained
  `DeleteIfUnchanged` boundary. The first prompt offers Retry, the second omits it and reports the
  failed retry, Skip retains the exact source, and exactly two delete attempts occur without a
  pathname rebind. A selected regular-file exact delete must also prove that same-walk discovered
  size becomes completed bytes only after committed removal.
- Connection/profile performance overrides must prove they constrain admitted work without creating
  mutation authority. In particular, an unbound Dummy Permanent Delete remains rejected even when
  `deleteMaxConcurrency` is configured; provider-direct deletion is permitted only as explicit test
  teardown and is not evidence for host admission.
- The Local delete TOCTOU dir-to-junction fixture is enabled in every test-enabled configuration,
  including Release, and must prove that recursive provider cleanup does not follow a raced target.
- A nested selftest setup helper that records `Skip` must return setup failure/stop to its caller,
  and the caller must translate that stop back to a successful declared skip rather than an unreasoned
  failure; the truthy `Skip` return value is not resource-creation success. Release-only missing-export paths
  must never continue into null COM-interface use.
- A nested Local recursive collision that chooses Keep Both must create the sibling at the child
  location (`name (2)` in the original parent) and leave the selected top-level destination name
  unchanged. The repeat-decision case copies 1,000 files with matching clashes in three
  different descendant parents. One checked Keep Both decision supplies two cached applications.
  Count applications because a diagnostic row can summarize repeated choices. Verify the original
  and renamed sibling at each collision and the bytes of all ordinary
  copies. The selected-root case must fail if the provider reports Skip and the host instead
  retries the complete selected root. `Fairstream_MovedTreeKeepsLiteralLinks` also runs a parallel
  same-filesystem Local Copy with a forward junction targeting that colliding child; the copied
  junction keeps its stored (source) target text while the Keep Both sibling, the source tree, and
  the pre-existing blocker remain unchanged, and a 4,200-junction tree copies with no link ceiling.
- `FileOps_MoveMergeIntoExistingFolderSameVolume` must inspect the admitted immutable plans and
  prove that a Local regular-directory-on-existing-regular-directory Move is Managed while a
  destination-absent same-volume regular file remains Native. A destination-absent Local directory
  is Managed because Local cannot prove the Native semantic-link transform. The merge case must expose a colliding
  child, not the top-level folders, through the central `Exists` conflict surface and must complete
  after the explicit child decision without losing non-colliding destination children. When another
  writable fixed volume is available, the same case must submit a real host-admitted cross-volume
  Local Move, assert immutable strategy `Managed`, exact destination bytes, and removed source; the
  environment-gated absence of such a volume is reported as a skip, never simulated by injecting a
  plan strategy.
- `Fairstream_RerunCopyIdenticalCollisionPrompts` must prove that a byte-identical existing file
  still enters the typed Exists conflict surface and changes only after an explicit decision; no
  digest-derived silent Skip is accepted.
- `Fairstream_ManagedMovePreservesUncopiedNewFiles` must pause a real host-admitted Managed folder
  Move after selected-child publication and before exact source cleanup, create an unselected source
  child, and then require `S_FALSE` / `Copied; source kept`. The injected child remains only at the
  source, the selected child remains published and is removed from the source, and no cleanup
  conflict prompt is allowed. This deterministic pause is a race-correctness fixture, not a timing
  assumption.
- When another writable fixed volume is available,
  `FileOps.SelfTest.LocalProviderCrossVolumeMoveNoFallback` must call the Local provider Move entry
  point directly and prove it returns `ERROR_NOT_SAME_DEVICE`, retains the complete source, and
  publishes no destination. The corresponding host-admitted cross-volume scenario remains Managed;
  the direct provider route must never restore its retired copy/delete fallback.
- The `Cinderstar_LegacyWriter*` publication cases use a bound Local source and an unbound Dummy
  destination so admission is truthfully Copy-only. They exercise bounded final-path verification
  for the legacy atomic-final writer: one transient miss converges to `S_FALSE`, permanent miss and
  wrong size fail after publication, and cancellation interrupts retry backoff. Every outcome retains
  the source; no case may arm Managed cleanup or report a commit-size-proof fallback.
- Recursive File Operations coverage must exercise both host-bridge and Local-provider traversal.
  The wide bridge case records retained-entry, queued UTF-16 path-byte, ancestor/directory metadata,
  and walk-depth high-water and requires them to remain within 4,096 entries, 16 MiB, 8 MiB, and
  128 descendant directory edges below the selected root (root depth 0). A test-only reduced depth ceiling must stop a two-item task at the second item,
  preserve the first published destination, reject every descendant below the ceiling, and record
  the exact depth-limit hit even when normal item continuation could otherwise apply. The Local
  fixture must use a 96-level extended-length tree below the recursive ceiling, exceed `MAX_PATH`,
  exercise both `CopyItem` and the single-item `CopyItems` route, and retain directory timestamps only
  until post-order restoration. Commands
  source contracts reject any return of the host whole-tree traversal stack or the Local
  `createdDirectories` metadata list.
- `Phase7_CopyRecursiveParallelismMatrix` retires its owned source and copied junctions immediately
  after verifying the copied reparse tag, before subsequent matrix fixtures run. Each removal requires
  fresh sandbox ownership admission and the canonical no-follow cleaner; a scope guard retries
  retirement on early case exits. Source, copied-file and link-target canary bytes must remain intact.
  Archive refusal for retained absolute links stays a failure and never triggers cleanup of failed runs.
- `Phase7_CopyItemsSaturatedPoolProducersHelp` starts three concurrent Local bulk `CopyItems` calls of
  eight folders each (copy/move concurrency 16, just-in-time discovery), more root walks than the shared
  scheduler has workers. Every call must return `S_OK` with each root completed once and fully copied,
  and at least one root walk must report `FileOps.CopyRecursiveParallel.ProducerInlineSteps` above zero
  (its producer copied items of its unserved walk itself). `Phase7_CopyItemWaitingProducerSeesCancel`
  holds the first file progress report of a `CopyItem` walk (its other queued items wait behind it on the
  provider's callback lock), requests the cancel through the operation control and requires the
  producer's own thread to ask for it while it waits for queue room; released, the copy ends
  `ERROR_CANCELLED` without copying every file. `Phase7_CopyItemWalkAtLimitParks` copies 300 files and a
  subfolder listed after them at concurrency 4 under a 2 MiB/s limit, so the walk sits at its active limit
  while the subfolder waits to be listed; the walk's `FileOps.CopyRecursiveParallel.IdleDispatches` must show
  at least one dispatch at the limit (on a machine with four or more logical processors) and no more than
  eight per item plus 256 (a parked walk is dispatched again only after a change it waits for); the copy runs
  with a bounded wait, so a walk that is never woken fails the case. `Phase7_DeleteItemsNestedRootsWake` calls
  Local `DeleteItems` with a folder, two nested descendants and a sibling that sorts between the parent
  and its descendants. Each of twenty rounds must remove the selected roots and report one successful
  completion per root within a bounded wait. A step that makes the parent ready wakes the parked job.
- `Phase7_SharedPerItemScheduler` uses two nonqualified copies of twelve selected files and two selected
  directories. It observes the second task waiting for exclusive admission while the first has concurrent
  per-item work and completed progress, then cancels the first. A bounded, cancellation-aware test checkpoint
  holds the second immediately after discovery starts so the test can stop discovery before dispatch; it then
  requires concurrent per-item work and completed progress in that task before cancelling it. Both completed
  receipts must retain the partial and cancelled-item outcomes, and cleanup releases the checkpoint before
  waiting for workers. Qualified shared admission and exclusive fairness have separate admission controls.
- I35 NAS nested Copy. `R0fSmb_NestedTreeCopyToShare` (R0f-SMB family) copies, through the host and the
  Local provider's own walker (Verify Off), a tree of four folder levels with files at every level, an
  empty folder and a folder of 300 small files to a unique child of `path.smb.primary`
  (`REDSALAMANDER_SELFTEST_SMB_ROOT`; the case checks the remote-sandbox rule itself and removes only that
  child). It requires `S_OK`, exactly the source tree with the same bytes, no staging artifact (`.rs-tmp` / `.rs-bak`), and every
  folder's last-write time equal to its source's within two seconds; it is an environment skip, with
  the reason, when the root is not configured, not a dedicated selftest UNC directory, or not reachable.
  In the R4 traversal family, `R4T5_LocalCopyHoldsNoDirectoryHandle` holds the first progress report of
  the only file of a `tree\a\b\c` Local Copy and requires every published folder to open meanwhile with
  share mode 0 and read access (an open that takes part in sharing), then every folder's last-write time
  equal to its source's once the copy has ended.
  `R4T6_LocalDirectoryRestoreChecksIdentity` holds the report the walker makes after publishing a
  folder's last file, then changes nothing (restored); renames the folder away and creates another folder
  at its path (the replacement keeps its time and stays empty, the renamed folder keeps the file, and the
  receipt reports the basic metadata lost with `ERROR_FILE_INVALID`, a Warning `metadata.basic.lost` on the
  card); replaces it with a junction (refused with `ERROR_DIRECTORY`, the target keeps its time); and
  repeats the unchanged and replaced runs with
  `REDSALAMANDER_FILEOPS_BIND_IDENTITY_UNSUPPORTED_PATH` on the destination, so the volume serial number
  and file index decide. R4T5 and R4T6 run each check through both Local walkers, `CopyItem` (the
  producer/worker walker, which a recursive folder takes) and `CopyItems` at concurrency 1 (the serial
  walker), and report every failing run, not only the first. `R4T4_LocalManyDirectoriesCopy` copies a
  1,885-folder tree three times at concurrency 4 with every folder's time restored.
- I35 NAS Copy and Managed Move through the host bridge. `R0fSmb_BridgeTreeCopyToShare` (a Copy whose
  destination provider is named explicitly, the same Local instance, takes the bridge) and
  `R0fSmb_ManagedMoveTreeToShare` (a Move to another volume) carry the nested tree of
  `R0fSmb_NestedTreeCopyToShare` and a flat folder of 40 files to a unique child of `path.smb.primary`;
  they require `S_OK` with folders ensured by the bridge, exactly the source trees (compared with a
  second copy of the fixture for the Move), no staging artifact (`.rs-tmp` / `.rs-bak`), no `bridge.publication.unknown`, no
  Move source left, and restored folder times. For unsupported folders compare the count from
  independent date reads with one localized `metadata.directory.unsupported` note. A generic file
  note cannot satisfy the check. When all dates match, require no folder note.
  `R4T7_BridgeCopyHoldsNoDirectoryHandle` holds the bridge before it restores `tree\a\b\c` (a test hold
  armed by `SetFileOpsBridgeDirectoryRestorePauseForSelfTest`) and requires every created folder to open
  with share mode 0 meanwhile, then every folder's time back. `R4T8_BridgeDirectoryRestoreChecksIdentity`
  holds the restore of a created folder and leaves it (restored), renames it away and creates another
  folder, file or junction at its path (replacement and junction target untouched, Warning
  `metadata.basic.lost`, intact parent restored). Check the replacement file’s kind, bytes and time
  and require `ERROR_DIRECTORY`. With `REDSALAMANDER_FILEOPS_BIND_IDENTITY_UNSUPPORTED_PATH`
  on the destination, require matching dates for the unchanged folders and an untouched
  replacement folder in the separate name-reuse case. Both run the parallel walker (Verify Off)
  and the sequential walker (Verify On). `R4T9_BridgeManyDirectoriesCopy` copies the 1,885-folder
  tree twice through the bridge with every folder's time restored.
- Pack and Unpack delete-after-success GUI coverage must prove that the archive prompt's captured
  `ArchiveDeleteAfter` choice reaches a central permanent `DeletePlan`, that the archive disappears
  asynchronously through File Operations, and that no private pathname-delete helper remains.
- Serial and parallel File Operations fixtures must inject the same traversal-limit generation/status
  and require the same task-terminal result, cancellation cleanup, and prompt teardown. A source-
  contract guard must prevent either executor from dropping a terminal input used by the other.
- Local case-only rename coverage must inject entropy failure and a raced temporary sibling. Entropy
  failure leaves the original source name intact; the collision case completes through fresh entropy
  while the unowned colliding temporary object remains byte-for-byte untouched.
- The local safety case and `FileOps_SmbMixedMove` drop the reply after a real native Move
  and after each forced case-only rename hop. Expect one unknown completion, no question or
  rollback, and exactly one surviving payload at the enumerated landing name. A first-hop
  loss leaves the private sibling. Record which storage route ran the check. A simulated
  response loss does not qualify a real disconnect or a mapped drive.
- `Floodgate_InlineF2WorkerQueueBypassAndInterlock` must prove that Inline Rename executes off the UI
  thread, bypasses global Queue waiting, still waits for an overlapping mutation owner, serializes
  both successful renames, and exposes bounded interlock-wait performance evidence. While the owner
  is paused immediately before mutation, every interlock scope must retain an exact bound authority
  chain and the observed chain must remain within the 1,024-node path-depth limit. A second round
  must cancel the waiter, prove that it never reaches the provider rename boundary, and leave its
  source name unchanged while the owning rename completes. Fake-clock rounds must prove clean-running
  reveal at exactly 500 ms, clean success without an active/completed card, immediate non-clean reveal,
  and once-visible-always-visible completion. The exact-destination round must accept one Overwrite
  decision backed by a rename/publication-capable bound receipt and complete conditionally; a second
  stable prompt after that grant is an immediate test failure, never a timeout or automatic retry.
  A final Skip round must admit a second rename onto an existing exact destination, submit the
  offered Skip decision, and require the task to end `S_FALSE` with a
  `Skipped`/`NotPublished`/`Retained` typed item whose status is `S_FALSE` (an intentional Skip is
  never `ERROR_PARTIAL_COPY`), the `item.conflict.result` diagnostic reporting the same
  `Skipped`/`S_FALSE`, the source file still present and the destination file still at its original
  32-byte size. It compares no bytes or hashes, so it does not prove either file's content unchanged.
- Commands cases that deliberately refresh a runtime plugin manager while
  module-backed work is in flight must treat deferred unload as case-owned
  state. After the work and owning UI are quiescent, the case must refresh the
  manager again and prove required built-in entries are loadable before it
  returns; unusable deferred placeholders must not leak into later cases.
- `settings_deferred_plugin_disabled_state_tracks_settings` uses ViewerImgRaw and
  Terminal, which hold their real unload gates for live interface instances. Verify
  that probe before crossing rediscovery; a legacy plugin without the optional
  unload probe cannot establish a deferred-state fixture. Cover disable and enable
  transitions while the old owner lives, disabled refusal after retirement, and
  ordinary re-enabled recovery without an extra Refresh. Keep the existing busy
  and not-supported results, then restore settings and the ordinary catalog.
- Tests for retained process-owned windows must obtain the HWND from an owning
  debug hook or another process-scoped lookup. A class-only `FindWindowW(...)`
  result is not valid teardown or identity evidence because another running app
  instance can own a window of the same class.
- File Operations action fixtures must reveal the exact task/action identity through
  bounded scrolling before invoking its retained control. A model expansion or
  `SB_TOP` is not a visibility witness. Terminal actions must first observe the
  popup's one-time completion-collapse transition; worker completion alone is earlier.
- Delivered-pointer tests must observe the injected message and its synchronous paint
  before pumping later native pointer events that may legitimately supersede it.
  Populate diagnostic snapshots before formatting them, rather than relying on the
  evaluation order of separate assertion arguments. Keyboard menu journeys establish
  keyboard selection with Home before testing subsequent arrow navigation; an initial
  Down can otherwise start from an unrelated hovered row.
- Commands GUI fixtures that restore pane providers or paths must wait for the
  restored paths and their asynchronous enumerations to complete before the case
  returns. When a fixture changes the active pane, teardown must also restore and
  verify the original active-pane FolderView focus; scope-exit may remain only as
  the failure-path fallback, not the successful handoff boundary.
- The host-services worker test uses its own Local filesystem and sandbox path
  for the missing-viewer request. Its worker callback and payload-retirement
  assertions remain independent of pane navigation and shuffle order.
- Commands GUI self-tests that continue after activating a focused file must
  account for any transient top-level viewer, prompt, or tool window opened by
  that activation. The test must wait for or close that transient UI and
  re-establish the intended pane focus before validating the next keyboard mode
  or focus-sensitive command.
- Commands GUI self-tests that drive modal prompts from a worker thread must
  keep UI Automation reads bounded and must always leave a path that closes the
  prompt. A blocked UIA provider call must degrade to a failed assertion with a
  trace message, not leave the owner window disabled and the suite waiting
  forever.
- Commands navigation-shell cases that close an owned pane modal must require
  the actual FolderView HWND to regain focus, not only stable path, history,
  item, and selection state. Product prompt teardown must pair its synchronous
  best-effort focus restore with the owning window's deferred, foreground-safe
  folder-focus message; failure diagnostics must include retained folder focus,
  Win32 focus, active window, foreground window/process, and owner identities.
- Commands GUI self-tests running on an owning window thread must not call UI
  Automation client operations in-process on that same thread when the provider
  can marshal work back to the owner. They must run the UIA operation through a
  bounded worker while pumping the owning thread, and must use the shared
  timeout/cancellation/join path; detaching a timed-out UIA worker is forbidden.
- Commands UIA workers must use an `IUIAutomation2` client with connection and
  transaction timeouts shorter than the operation deadline. The declared total
  budget must reserve time after that deadline to request the worker stop and
  call `CoCancelCall(...)` for the registered COM call. A normal blocked-provider
  timeout therefore completes and returns a failed helper result inside the total
  budget; joining is allowed only after completion is observed, and a worker must
  never be detached into a later case. If Windows violates both its UIA client
  timeout and COM cancellation contracts, the harness must fail fast instead of
  performing an unbounded join. The deterministic blocked-operation case must
  ignore the stop token through the operation deadline, finish inside the reserved
  cancellation window, and prove the failed result returns within the declared
  total budget without requiring an unhealthy desktop provider.
- Commands self-tests that validate Win32 clipboard formats must treat the
  clipboard as desktop-global state: do not run clipboard GUI cases in
  parallel, use bounded `OpenClipboard` retries for reads, report the open owner
  and registered-format availability on failure, and allocate DROPFILES read
  buffers with room for the trailing null terminator.
- A Commands clipboard fixture that must preserve existing clipboard formats
  before mutation must skip, with the exact unsupported format/carrier reason,
  when a valid descriptor or medium cannot be represented faithfully. This
  decision happens before any clipboard mutation. Malformed descriptors or
  medium masks and failures while reading or preserving supported media remain
  test failures; do not turn runtime failures into prerequisite skips.
- A Shortcuts clipboard fixture must successfully clear the clipboard and reach
  its existing bounded quiet point before the single product copy attempt.
  Setup failure remains a failed test. Confirm the settled selected grid row
  and focus before copying; retain owner, open-window, sequence and focus
  diagnostics without retrying the product operation or relaxing TSV assertions.
- Batch Rename preview-copy setup uses the defaulted `ClipboardSetupProbe` output of
  `ClearClipboardContents` to require successful clear and quiet before one product-copy
  attempt. Metadata records setup stage/error, sequence and owner/opener identities;
  Boolean command failure is not attributed to a stale Win32 error. Failure stops dependent
  copy/read actions. Readback reports system/fallback stage, equality and character counts
  without contents; this does not add a system-read requirement to legacy fallback policy.
- `cmd_preferences_dialog_viewers_copy_follows_reordered_columns` must likewise
  require successful clear/quiet setup and recheck the selected mapping and grid
  focus after setup message pumping, before its single product copy attempt.
- That Viewers fixture and the path-detail copy in
  `cmd_pane_fileops_popup_throughput_disclosure` require an actual system-clipboard
  read. DxUi's debug fallback text cannot establish that witness. Capture
  OpenClipboard/GetClipboardData/GlobalLock errors immediately, before message
  pumping or cleanup changes the thread error. Retain read/fallback stage, lengths,
  owner/open-window identities and native/retained focus without logging contents.
  The path-detail witness separately reports publication generation, ownership
  before/after read and exact text equality. Persistent setup/read contention stays
  failed under the existing bounds; no product copy is retried.
- Commands GUI self-tests that dispatch pane commands through `WM_COMMAND` and
  depend on the focused pane must wait until the intended folder-view HWND is
  the actual focused folder view after transient UI cleanup. A single
  `SetActivePane`/`SetFocus` call is not durable evidence when queued focus
  restore or focus-loss messages may still run.
- Commands GUI self-tests that reactivate focus-exit modes such as integrated
  Quick Search must dispatch every initial and repeated activation through the
  real `WM_COMMAND` route, then reassert stable folder-view focus before sending
  synthetic `WM_CHAR` input. Direct command-method calls are model-level setup,
  not end-to-end command-routing evidence. `WM_KILLFOCUS` is a valid product exit
  path for those modes, so active debug state alone is not enough evidence that
  subsequent typed input is isolated from queued focus changes.
- Broad-order Quick Search integration must wait for both the pane path and the
  complete fixture item set with the same scaled 10-second settle budget before
  injecting input. Preferences retained-page navigation must likewise wait up
  to a scaled 5 seconds for the combined category, page title, resize, and scroll
  state after a real category click; these waits remain condition-based and
  return immediately when the observable state is ready.
- Commands GUI self-tests that call Win32 `SetFocus` must assert the resulting
  focused HWND, such as by polling `GetFocus()`, rather than comparing
  `SetFocus`'s return value with the target. `SetFocus` returns the previous
  focus HWND on success, so direct equality with the target is valid only when
  the target was already focused and is order-dependent test evidence.
- Standalone DxUiTests that assert real Win32 `GetFocus()`,
  `GetForegroundWindow()`, `GetGUIThreadInfo().hwndCaret`, or menu/popup
  foreground ownership must not issue unguarded focus/foreground probes or
  discarded `SetForegroundWindow(...)` calls in test bodies. Same-thread
  focus/caret assertions use `TryFocusDxUiTestWindow`; foreground-owned
  popup/menu assertions use `TryActivateDxUiTestWindow`. If the current session
  cannot provide the required interactive or foreground-capable desktop, the
  foreground-dependent test must print `SKIPPED:` with a reason and return.
  This is an environmental precondition, not quarantine or nonblocking flaky
  policy.
- `DxUiTests.exe --no-activate` is valid only with one explicitly selected
  focus-independent suite. Menu and NativeTextInput reject that switch. The
  default multi-suite developer run changes the host-window activation policy
  at each suite boundary, so only those two focus-sensitive suites may activate.
  ViewerPETests and ViewerSqliteTests likewise expose separate
  `--group=noninteractive` and `--group=interactive` entry points; exact
  focus-independent ViewerPE cases automatically install the guard, and a
  no-activation request for an activation-required case fails closed.
  ViewerSqliteTests prints a profile-aware coverage ledger (`registered`,
  `executed`, `passed`, `failed`, and `intentionally_skipped` with per-case
  `[  SKIPPED ]` reasons such as `debug-only` in Release `--group=interactive`
  or `non-asan-only` in ASan Debug) so zero-compiled-interactive builds record
  intentional skips explicitly rather than hiding behind a silent pass.
  ViewerPE accepts one exact registered case name alongside either group to
  run that case through its fresh-process parent. Unknown names and names in
  the other activation class fail before launching a child. Group selection
  cannot be combined with `--no-activate`. This focused invocation retains
  the child's timeout, containment and foreground-restoration boundary, and
  does not qualify the rest of the group. Interactive invocation still requires
  the runner's desktop lease and agreement to the time.
- Each ViewerPE harness process MUST acquire a unique WebView2 user-data directory
  beneath its marked run's scratch root and set `WEBVIEW2_USER_DATA_FOLDER` before
  creating a browser environment. It must override an inherited profile and fail
  closed if isolation cannot be configured. Never attach tests to an independently
  running application's browser profile or clear that application's browser data.
  The real HTML/PDF security fixture reads back the WebView2 environment's actual
  user-data folder and requires it to equal the authorized owned profile, alongside
  its unchanged private-origin, navigation, scripting and byte-bound assertions.
- ViewerPE's fresh-process parent captures the prior foreground HWND/process/thread,
  keyboard focus and last-input tick before each activation-required child. Every
  post-launch return must join the root, contain only its own descendants, observe
  zero active job processes and release the job before attempting restoration. A
  separate bounded five-second cleanup budget does not extend or pass an ordinary
  case timeout. Before writing any desktop state, first observe whether the exact
  saved foreground HWND/process/thread and remembered keyboard focus are already
  restored. That observation requires no restoration writes and remains valid
  after directed keyboard input changes the last-input tick. When restoration
  writes are needed, changed input, a replaced saved window or another app's foreground
  window refuses restoration and leaves that desktop untouched. A different HWND
  in the saved app's process is also unrelated; the PID alone grants no authority.
  Both the outer suite and nested six-cycle churn stop before another child after a
  failed containment/restoration boundary. Ordinary case failures still collect
  subsequent cases when that boundary is intact.
  Restore by reactivating the saved foreground, then verify its remembered keyboard
  focus; do not attach foreign input queues or call `SetFocus` on foreign controls.
  Directed ViewerPE cases do not move the pointer, so cleanup must not reset an
  untouched cursor. The warning surface and runner lease alone do not implement
  this restoration.
- FileOps overwrite-preservation coverage uses the shared process-owned desktop
  observer independently of its exact source/destination bytes, BLAKE3, file IDs
  and closed inventories. Foreign desktop changes remain diagnostic; every owned
  foreground transition and any observer/drain failure still fail. Observation
  covers the negative controls and final settings restoration without restoring
  another application's desktop state.
- ViewerSpace's nonactivating analysis UIA case MUST observe ownership rather than
  require desktop-global cursor/foreground equality across the whole scenario.
  The person and independent applications may continue using the desktop. Hold
  `ScopedWindowActivationBlocker` and the shared `ScopedNonActivatingDesktopObserver`:
  every observed owned foreground transition, including a transient transition
  followed by foreign foreground, fails. Guard, capture, hook and bounded drain
  failures also fail; last-input changes never waive those failures. Record foreign
  foreground/cursor/input changes separately without logging unrelated window text
  or restoring focus/cursor state. The observer's private message-only name event
  drains prior callbacks within 250 ms; the existing native case deadline is unchanged.
  The UIA helper, its snapshot fixtures and observer contain no activation, physical
  pointer, input-injection or input-queue-attachment calls. Source contracts enforce
  those bans alongside native ambient-interference and negative-control tests.
  Simulated observations never qualify real pointer input or interactive behavior.
  Its export lifetime fixture records queue admission, event readiness, observed
  projection/worker state. Diagnostic launches select the existing bounded
  preparation metrics through the governed JSONL environment before plugin load,
  with an owned sandbox output; the standalone harness does not link the sink API.
  Diagnostics retain the five-second worker gate, 500 ms Close
  and eight-second retirement predicates; a passing repeat never clears a failed
  or interrupted Full run.
  The out-of-context event stream uses the documented ordered delivery of
  [SetWinEventHook](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-setwineventhook).
  [GetLastInputInfo](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-getlastinputinfo)
  is diagnostic because its timestamps need not increase and do not identify the input producer.
- ViewerPE's noninteractive timeout regression launches only its exact private
  blocked child, waits for its named readiness event, observes no top-level HWND
  owned by that child, then deliberately times out at 100 ms. It must join the root,
  observe zero active job processes and release its job owner. This proves the
  timeout containment path; it neither asserts global foreground stability nor
  substitutes for native activation-restoration qualification. Only that private
  fixture expects a timeout; ordinary case timeouts remain failures. Empty, repeated
  or normal-case readiness-event arguments are rejected before test execution.
- ViewerText encoding-picker tests stop dependent input when F8 cycling, UTF-8
  restoration, Escape cancellation or close-during-filter checks fail. A missing
  picker/control or failed commit post triggers cancellation only for a picker
  whose process and owner match the test viewer; an undiscovered picker permits
  closing only the owned viewer. Normal viewer cleanup remains outside the picker
  sequence, and cleanup never changes the failed assertion into a pass.
- ViewerSpace tooltip paint validation captures the frame immediately after its
  synchronous debug-show hook returns, before pumping queued hover dismissal.
  The witness retains nonempty tooltip state and an increased real paint count;
  a queued `WM_MOUSELEAVE` must not turn a completed paint into a false failure.
- ViewerSpace idle-timer validation requires a live viewer on the current owner
  thread and successful synchronous invalidation/repaint. Read the actual rearm
  snapshot before pumping queued messages or logging: a legitimate idle tick
  may already stop the timer. Retain initial-idle, immediate-rearm and final-idle
  observations and both existing bounded idle-stop assertions.
- Modal DxUI menu tests may use the test-only popup state probe to observe input
  during an unrelated owner-message flood. The modal loop must dispatch real
  mouse/keyboard input first, then state probes for its live popup chain, before
  ordinary owner traffic; otherwise the measurement can be starved even when
  the product input path is responsive.
- Native menu sessions opened from the keyboard must ignore an initial left- or
  right-button release that has no matching popup button-down. Menu regressions
  that inject such an orphaned release must remove any unexpected queued command
  before it can open a modal prompt, so a failed assertion cannot wedge the
  remaining broad selftest run.
- Self-tests that validate an external process by reading a marker file must
  wait for the expected marker content, not only for file existence. Process
  launch and shell redirection can create the file before the first line is
  flushed, especially in full-suite order.
- Self-tests that validate file-action macro expansion through an external
  marker must match the documented macro context. Macros expanded inside an
  `arguments` template are Windows command-line arguments and therefore include
  the quoting/escaping needed for safe argument boundaries.
- File-action selected-path lease lifecycle tests must poll to the bounded
  process/retention quiet point and retry transient filesystem status-query
  errors. A transient observation error is neither proof that the lease still
  exists nor proof that cleanup completed. Terminal failures must report the
  injected fault, exact lease path, final existence/error observation, and poll
  count so retention bugs can be distinguished from probe races.
- File-action selected-path format coverage must assert the complete UTF-16LE
  byte stream: BOM, original nonempty record order, exact CRLF after every
  record, Unicode and long records, duplicate preservation, and rejection of
  NUL/CR/LF before manifest creation or child launch. The registered creation,
  record, streaming, and child-parse cases are
  `file_action_selected_paths_creation_contract`,
  `file_action_selected_paths_record_contract`,
  `file_action_selected_paths_streaming_perf`, and
  `file_action_selected_paths_child_parse`. The representative SearchService
  child must parse the grammar and report `parsed:<count>`; an existence check,
  BOM-only check, or substring search is not consumer evidence.
- `file_action_selected_paths_identity_cleanup` must prove deletion of the exact
  live manifest and preservation of a same-path different-identity regular file,
  a same-path reparse point and its target, and both the old and replacement
  trees after the validated root is moved/replaced. Creation/root handles must be
  closed before launch so the representative child can read and deliberately
  replace the manifest; the replacement must survive lease cleanup.
- `file_action_selected_paths_recovery_bounds` must prove that only old regular
  manifests inside the validated private root are reclaimed. Fresh, locked/live,
  directory, reparse, shared `%TEMP%`-shaped, and out-of-root controls must
  survive. The case must exercise zero-time cutoff, a missing continuation
  cursor, entry and deletion cutoffs, and bounded multi-pass convergence while
  reporting inspected/deleted/skipped/error/bound/pass observations.
- `file_action_provider_record_rejected_in_command_route` must inject a
  provider-supplied CRLF record through the public viewer-command route and
  prove precise localized `ERROR_INVALID_DATA` feedback with no child process.
  `user_menu_populates_and_dispatches_configured_actions` must likewise send
  the real User Menu manifest to the exact child parser. Helper-only plan tests
  cannot replace these command-route boundaries.
- Preferences page-specific self-tests should navigate to their setup page by
  named category selection or the documented visible root-row helper. They must
  not encode `End` plus a fixed number of `Up` keys as a shortcut for a page,
  because expanded child nodes and visible root-order changes make that setup
  order-dependent. Dedicated category-tree tests remain responsible for
  validating real keyboard Home/End/Up/Down behavior by delivering paired
  `WM_KEYDOWN`/`WM_KEYUP` messages to the focused category-tree HWND. Calling the
  retained tree control's `OnKeyDown(...)` method directly is model coverage and
  cannot replace the HWND routing test.
- UI self-tests that assert no unrelated host repaint churn during a stimulus
  must first wait for the unrelated host's debug render count to settle after
  navigation and page setup. Pending renders from setup must not be charged to
  the action under test, but the stimulus window may still require zero extra
  unrelated renders, resize churn, or resize failures after that settled
  baseline. The settle wait must require a meaningful idle window with multiple
  unchanged samples; a single unchanged poll is not enough evidence that
  pending setup paints have drained.
- Repaint-churn baselines must be captured after foregrounding, hit-test
  preparation, `UpdateWindow`, and other setup that can pump messages or
  invalidate UI hosts. Those setup paints must not be measured as part of the
  stimulus being validated.
- UI self-tests that assert render-count budgets for the stimulated host itself
  must also measure from a settled pre-action baseline to a settled post-action
  snapshot. Render-count deltas captured around a single message-pump pass are
  order-dependent evidence because queued setup, hover, or paint work can be
  charged to the wrong action.
- Preferences category-switch coverage records both render and invalidation
  deltas across the same settled interval. It must require at least one render,
  bound the invalidation source, and prove renders are attributable to those
  invalidations plus at most the explicit page-switch redraw. A smaller fixed
  render ceiling that rejects fully attributable work under broad-process load
  is not a valid stability gate.
- UI self-tests that drive a control through debug-only helpers and then assert
  repaint evidence must make the stimulus deterministic: establish a scrollable
  starting position, verify the behavioral state change such as scroll offset,
  and force/update the target window's paint when the helper invalidates without
  going through the real message dispatch path.
- UI self-tests that assert hover-dependent state after pointer clicks must keep
  the real cursor position and synthetic mouse messages aligned. Sending
  `WM_MOUSEMOVE` without moving the cursor can be overwritten by normal message
  pumping and turn hover assertions into current-desktop artifacts.
- UI self-tests that wait on debug snapshots must format failure diagnostics
  from the post-wait snapshot, not from a snapshot captured before the wait.
  This is required for focus/scroll assertions where the observed state can
  change while the wait helper is polling.
- UI self-test layout snapshots consume the last completed normal render. A
  missing layout may request a future paint with ordinary invalidation and retry
  under a bounded deadline, but the snapshot helper or timer-driven test step
  must not force a synchronous nested redraw. In particular, it must not call
  `RedrawWindow(..., RDW_UPDATENOW, ...)` or an equivalent immediate paint from
  the active self-test callback: deep UI/test call stacks plus the graphics
  driver's `EndDraw` path can exhaust the UI-thread stack.
- Large UI self-test fixtures must remain in separately compiled phase dispatch
  helpers rather than one combined switch frame. Debug PDB frame evidence must
  retain material headroom beneath the default 1 MiB UI-thread stack for nested
  popup/rendering and crash-reporting calls; when a phase helper grows toward
  256 KiB, split it before adding more stack-resident fixtures. File Operations
  source-contract coverage must reject recombining its Phase 10–13 dispatchers.
- UI self-test debug snapshots that expose retained focus targets must report
  `None` when no DxUi control currently owns retained focus. Family-specific or
  optional controls must be pointer-guarded before comparison so a null retained
  focus cannot be misreported as a control that is absent on the active page.
- UI self-tests that expose both native focus ownership and retained DxUi focus
  targets must assert those states independently. Native focus on another child
  HWND, such as a dialog category tree, does not require a DxUi host's retained
  focus target to become `None` when the retained control still belongs to that
  host.
- UI self-tests that send native edit messages to a DxUi text-input target must
  wait for both the retained DxUi text-field focus and a valid focused Win32
  input target after any deferred rebuild, search refresh, or list rebind. A
  matching retained focus target alone is not enough evidence that native
  `WM_CHAR` / edit-message routing is ready to receive input; tests that probe
  compatibility `EM_SETSEL` / `EM_REPLACESEL` paths must drive the native DxUi
  host target and retained text session directly.
- UI self-test debug snapshots that expose a single `focusTarget` field and use
  it to drive keyboard input must report the active native-focus owner, not a
  retained-only DxUi control from a host that no longer owns native focus.
- GUI Tab-traversal self-tests must include retained focus, native focus
  ownership, and modifier-state evidence in failure diagnostics when those
  states can affect routing. Ordered traversal scripts must stop at the first
  failed step instead of continuing into cascaded focus traces that obscure the
  original failure.
- The shared Commands message pump must be cooperative and bounded. It must not
  drain the queue indefinitely because active DxUi hover, cursor, timer, or
  paint traffic can otherwise turn a bounded wait into a long-running queue
  drain and hide the real test step duration.
  It reuses the canonical TestSupport dispatch primitive one message at a time,
  yields after at most 512 messages or a ten-millisecond cooperative budget between calls,
  and services at least one pending message. An already-started window procedure
  is not preemptible, so its duration can exceed that budget. Caller deadlines,
  cancellation and focus/clipboard ownership predicates must be checked again
  between pumps; do not reset deadlines, retry product commands or treat cached
  clipboard fallback as a successful system read.
  `settings_commands_pump_yields_under_replenished_work` exercises that Commands
  wrapper with finite, costly, replenished private messages in an owned
  message-only window. It proves the caller observes cancellation with work
  still pending, drains only its stopped fixture's payload-free messages on every
  exit and proves a fresh fixture progresses afterward. Duration is measured;
  there is no tight elapsed-time assertion or assumption that the UI queue
  contains only fixture messages.
- Long sequences of direct UI paints or reconstruction cycles MUST service the
  message queue between bounded batches through the canonical test pump. A
  synchronous paint does not replace normal message retrieval: starving the queue
  can make Windows create a DWM-owned `Ghost` window and invalidate real foreground
  input and focus observations. Keep pumping outside timed paint scopes, retain
  foreground/focus assertions, and never disable Windows ghosting to qualify a test.

## Artifact Contract

Self-test artifacts must preserve enough detail to explain why a run passed, failed, or skipped:
- `results.json` records final case status and reason,
- `trace.txt` records supporting diagnostic context,
- `perf_metrics.jsonl` must be preserved when the scenario emits performance metrics,
- archived copies under `Specs/TestRuns/` must keep those files intact.

Archive-to-repo discovery must only accept a candidate repository root when it
contains all of:
- `RedSalamander.sln`,
- `Specs/TestRuns`,
- a `.git` directory or `.git` worktree file.

The parent walk from the executable directory must remain explicitly bounded.

Filesystem-heavy Commands and Compare selftests MUST use the shared
`SelfTestCommon` helpers for repository-root discovery, Local AppData lookup,
directory creation, UTF-8 file writes, stable device hashing, bounded JSON
unsigned-integer extraction, and MTP debug-export loading instead of maintaining
per-suite copies. Repository discovery honors `REDSALAMANDER_REPO_ROOT` and must
work from a normal checkout and a `.git` worktree file. The MTP loader applies
the product plugin-manager eligibility rules, including disabled/deferred paths,
pins the DLL with `LoadLibraryExW`, and validates a typed debug export before it
is called.

Source-contract tests MUST NOT pin product implementation wording, private member
order, helper spelling, or other source layout when a compiled behavioral test or
debug seam can verify the requirement. Source inspection remains appropriate only
for contracts that cannot be observed in the built artifact, and such tests must
state why behavioral coverage is unavailable.
Existing source-only guards must tolerate formatter alignment and line wrapping while
retaining their required and forbidden expressions, uniqueness and ordering checks.
Whitespace normalization does not turn a structural check into runtime evidence.
Guidance-reading source guards must use the canonical project or shared skill paths
named by `AGENTS.md`, including `.agents/skills/` for project skills.

## Menu and command-surface validation

- `main_menu_information_architecture` validates direct ownership and relative order for the Files, Edit, Commands, View, and Help menus; the intentional two-position Path from Other Pane contract; the Left/Right Terminal Pane placement; the popup Terminal command; Change Case/Attributes; registry mappings; and high-value default shortcuts.
- `command_surface_coverage_contract` requires every canonical command registry entry to have exactly one reviewed classification in `RedSalamander/SelfTest/Commands/CommandSurfaceCoverage.inc`. It opens the unfiltered Folder and Terminal Command Palette projections, requires one visible row per context-eligible palette-visible command, and fails if a palette-visible canonical command is unreachable from both contexts.
- `Tools/Tests/ResourceLocalizationContracts.Tests.ps1` validates base/satellite menu-tree parity, the exact reviewed FolderView/viewer/Monitor command sequences, and one unique actionable static access key per separator-delimited sibling group. The hidden ViewerText encoding catalog is picker data and is the only menu-resource mnemonic exemption.
- `viewer_text_encoding_picker_open_and_filter_full_catalog` exercises two consecutive F8 cycles and the process-local catalog cache; opens the localized picker with its current row selected and visible; proves Escape and close-during-filter teardown preserve state; proves the full catalog is present; exercises zero-result, codepage, and rapid replacement filtering; verifies disabled/reenabled OK state; commits Windows-1252; and confirms the main Encoding menu check state.

## DxUi Popup Validation

For command selftests that validate migrated app chrome using DxUi popup menus:
- owned `DxUi_ContextMenu` popup windows are an authoritative “menu opened” signal,
- popup dismissal may be validated by observing that owned popup window close, not only by `GUI_INMENUMODE`,
- tests must not rely on `GUI_INMENUMODE` alone once the validated surface routes through the shared DxUi popup path instead of a native Win32 menu loop.

## DxUi Pointer Validation

For command selftests that validate real pointer interaction on DxUi controls:
- a target inside a scrollable DxUi host must be scrolled into the viewport
  before the selftest sends mouse messages,
- debug host/client rectangles consumed by pointer tests must be in the target
  HWND's client coordinate space after any `ScrollPanel` offset has been
  applied,
- a control's semantic `IsVisible()` state is not enough to prove it is
  onscreen and clickable when the control lives in scrollable content.

## FolderView Current/Selection State Validation

The FolderView current-item and selection contract requires deterministic Commands coverage through these exact cases:

- `folder_view_focus_invariant_generic_rebuild` covers surviving-current preservation, single and multiple disappearance, first-successor and nearest-predecessor repair under keyed sort and Sort None, filter and hide repair, empty and repopulated results, and agreement among index, name and focused flag at each checkpoint. Capture the filter and Hide Selected repair reasons at the first matching completed enumeration. A later refresh can record the surviving identity before the fixture reads the settled state.
- `folder_view_empty_background_keeps_current`: drive real left misses with every modifier combination and a pointer right-click miss; require selection clear, current/ownership retention, anchor reset, drag disarm, no item pointer target, and pending removal-focus eligibility unless a later gesture actually changes current. Keyboard context-menu routing must remain selected-or-current and must not use a synthetic point hit-test.
- `folder_view_focus_memory_bounded_lru`: cover insert/update/touch, 513th-entry eviction, 512 KiB payload eviction, oversized/unsupported no-cache behavior, deterministic LRU ordering, and both caps after every mutation.
- `folder_view_focus_memory_navigation_roundtrip`: cover A → B → A, Back/Forward, and identical path text under different provider/context identities; current restores independently while selection is empty after every actual navigation.
- `folder_view_selection_input_contract`: cover plain/Ctrl/Shift/Ctrl+Shift pointer and keyboard ranges, unmodified navigation, Alt+Up/Down selected-identity traversal, Space, Insert, Escape, Select All, inversion, masks, item/right/background clicks, current-on-button-down, anchor rules, notification ownership, and current/selection independence.
- `cmd_pane_selection_select_calculate_directory_size_next_keeps_navigation_shell_stable`: cover Space from both unselected and selected current folders, the immutable post-toggle selected snapshot, size start/cancellation and stale-result rejection, next/no-wrap movement, destination-not-selected behavior, final status state, navigation-shell quiet points, and Quick Search Space remaining text with no size request.
- `folderView_empty_folder_state`: require zero real/current/selected/anchor state plus a separate parent Invoke action; cover Enter/double-click/Backspace, root callback, and filter-empty/host-message/busy/cancel/error exclusions. The action is never an item command or drag source.
- `folder_view_selection_refresh_filter_contract`: cover surviving selection, removal/filter/hide no-resurrection, Select All followed by filter/unfilter, new-item-after-Select-All, ordinary disappearance/reappearance, rejected result preservation, and unselected automatic current repair.
- `cmd_pane_navigation_directory_impact_preserves_selection_across_chained_renames`: cover selected-only proven rename-chain transfer to the final identity and prove that an unselected rename chain stays unselected.
- `folder_view_drag_source_target_contract`: cover selected-or-current immutable drag snapshots, system drag-threshold rectangle, source membership after modifier transitions, Ctrl+Click deselection, lifecycle disarm, empty-background movement, double-click isolation, and agreement with command fallback.
- `cmd_pane_folderView_activation_press_keeps_selection`, `cmd_pane_folderView_activation_press_modifiers` and `cmd_pane_folderView_activation_press_drag_and_double_click`: with the left pane active and three items selected in the right pane, cover the first press in the right pane. A plain press on an unselected item, on a selected item and on empty background keeps the three selected, makes a pressed item current and makes the pane active; the second plain press replaces the selection; a middle-button press only activates; a press while the same pane's navigation bar holds the focus follows the ordinary rule. Ctrl, Shift and Ctrl+Shift presses give the active-pane results. A drag from an unselected item drags and selects that item alone, a drag from a selected item drags the selection, and a double-click opens the folder under the pointer. The cases send the button messages to the owned FolderView and belong to the activation-required Commands suite.
- `folder_view_selection_visibility_restore_contract`: cover Hide Selected/Unselected plus Show, hidden/system visibility, filtered masks/inversion, explicit Save/Restore timing, and non-actionable rename provenance.
- Existing host-owned Delete/Move cases must also assert exactly-one-current and the selection-only ownership-epoch rule while retaining exact-per-source-`S_OK`, provider/folder/sort, newer-enumeration, and immutable-target gates. At least one keyed-sort fixture MUST deliver provider enumeration order different from resulting display order and prove that host removal uses the canonical successor/predecessor comparator, excludes every proven-removed identity, and never applies a captured display index to the raw payload.

These cases must use source-derived inventory and assertions. Do not hardcode mutable suite totals into normative text.

## NavigationView DxUi Text-Host Validation

For command selftests that validate NavigationView address-bar edit mode or full-path popup edit mode:
- `NavigationViewDebugSnapshot` is the authoritative contract for edit visibility, focus target, current edit text, selection range, `currentEditUsesNativeTextInput`, `currentEditHostHwnd`, the active backend-neutral `currentEditInputHwnd`, caret screen rectangle validity/coordinates, and active composition start/end state,
- tests must not enumerate descendant native `Edit` / `RICHEDIT50W` windows to prove edit mode, because NavigationView no longer exposes a visible native edit child and no longer installs NavigationView policy on a hidden child edit surface.
- path-region keyboard activation selftests must verify active native IME composition owns Enter/Escape/Tab before NavigationView submit/cancel/tab policy runs.
- edit-suggest keyboard-routing selftests must verify active native IME composition owns Up/Down before NavigationView suggestion-selection policy runs, so candidate/navigation keys do not change edit-suggest selection while composing.
- address-bar edit clipboard coverage must verify the focused DxUi host remains active and pane-level Select All, Copy, and Paste commands mutate/copy the edit text instead of falling through to FolderView command handling.
- invalid-path validation coverage must assert edit mode remains active and `NavigationViewDebugSnapshot::currentEditHelpText` exposes the rejected path text through the retained DxUi `TextField` HelpText contract.
- NavigationView pointer and region-keyboard selftests must not inherit the
  navigation-bar visibility left by earlier commands. Before using hit-test
  rectangles or `DebugFocusNavigationViewRegion(...)`, they must snapshot the
  previous navigation-bar visibility, reveal the target pane's NavigationView,
  wait until its child HWND is visible, and restore the original visibility
  before returning.

## Preview Pane and ViewerVLC Validation

For command selftests that validate embedded preview behavior:
- `FolderWindow::PreviewPaneDebugSnapshot` is the authoritative contract for preview activity, source/host panes, selected Folder/Preview tab, hosted plugin ID, tab-strip HWND and tab hit rectangles, Preview close visibility, tab-strip visible/pending tooltip text, content HWND, embedded viewer HWND, and embedded viewer instance identity.
- Preview tests must verify that embedded viewers do not take keyboard focus from the source pane, that focus changes reuse the current embedded viewer instance and HWND when the resolved plugin is unchanged, that stale content is cleared before the new file is reported as rendered, and that preview close/replacement persists changed plugin configuration.
- Preview source-contract tests must cover menu-bearing embedded viewers so Preview-appropriate menu options remain reachable from right-click context menus without requiring a visible embedded menubar or standalone filename/header chrome, while standalone-only actions and shortcut labels stay out of the embedded menu.
- Preview responsiveness coverage must verify that rapid same-plugin and cross-plugin preview switches do not wait for slow media/player teardown on the UI thread.
- Preview source-contract tests must cover embedded media audio-only paths so VLC visualizers cannot create top-level player or visualization windows outside the Preview host.
- When saved viewer associations are empty or resolve only the default text viewer, preview tests must cover the built-in embedded viewer defaults before `builtin/viewer-text` fallback.

For command selftests that validate `builtin/viewer-vlc`:
- `WndMsg::ViewerVlcDebugGetSnapshot` is the authoritative contract for HUD state, volume/mute state, snapshot dimensions, Fluent icon glyph usage, filled-button HUD styling, and outstanding asynchronous load-work count.
- Wheel-seek coverage must exercise both normal viewer surfaces and libVLC-owned child video windows so embedded preview and standalone playback keep the same wheel behavior.
- Slow-stop coverage must use `WndMsg::kViewerVlcDebugSetStopDelay` to ensure media-to-media preview switches, including video-to-audio transitions, avoid slow player retirement, media-to-image preview switches stay responsive while VLC player cleanup continues in the background, and VLC debug snapshots must assert that the embedded video surface remains a child of the preview viewer after same-plugin media navigation.
- Cleanup-gate retirement timing must first wait for the snapshot's outstanding load-work count to reach zero. Earlier opens may still own worker jobs under broad-suite load; those jobs are not evidence that the gated retirement cleanup failed.
- Async terminal-state coverage must use `WndMsg::kViewerVlcDebugSetAsyncControl` to force loader-submit failure, load-completion payload-post failure, delayed stale load completion, and close-completion payload-post failure. It must prove that loading terminates, no stale player attaches/plays, retained parent/video HWNDs stay hidden and valid until cleanup, every payload-post fallback is drained on the UI thread, each window identity is destroyed once, and `ViewerClosed` is delivered once.

## Search-Specific Coverage

Search coverage follows the same contract:
- local, fallback, indexed, and service search cases stay declared,
- ReFS validation stays declared even on machines without ReFS,
- a selected authorized sandbox on a filesystem other than ReFS records `skipped` with a reason instead of
  silently omitting the case or writing to another volume.
- Local direct-SQLite positive-path fixtures that seed from the real volume require
  a readable NTFS journal/MFT seed. Missing capability remains an explicit skip.
  After seeding, inspect the requested persisted Ready volume and supply its exact
  nonzero journal ID/cursor through the one-shot test probe immediately before each
  query. Assert the stored/current probe facts, original candidate results and
  read-only/snapshot behavior. Clear an unconsumed probe on every exit. This is a
  controlled query-path witness, not a claim that an active physical volume stayed current.
- Synthetic foreground-service SQL failure, partial-query recovery and prefilter
  fixtures may use the existing test-only direct-route override, scoped to their
  contained child and restored on exit. Their purpose is to reach the injected SQL
  path independently of unrelated volume writes. They do not qualify live freshness.
  Keep the real stale-root/service fallback and exact-cursor policy rejection cases
  separate and execute them alongside the positive-path fixtures.
- A readable journal is a capability precondition, not proof that the persisted
  cursor still equals the live cursor after fixture, database or log writes.
  Test-enabled direct-query failure diagnostics retain the actual stored volume
  state and stored/live journal IDs and cursors from the last direct-route attempt,
  resetting unknown facts on retry and retaining a cumulative probe count. These fields
  observe the existing freshness decision; they do not override it or establish
  currentness for a query that did not perform that probe.
- SQLite service no-wait query tests must distinguish a healthy service that
  answers by live scan from host fallback. `DEGRADED_NO_INDEX` means the service
  stayed healthy but could not use a ready/current database; only
  `SERVICE_UNAVAILABLE` means the host switched away from the service
  transport.
- Service tests whose assertion is not about the default ProgramData database
  must use isolated foreground-service storage paths so pre-existing local
  SQLite state cannot change the result.
- Service status tests must cover every persisted SQLite volume state that affects
  query cutover. `CURRENTNESS_UNPROVEN` must report cutover blocked before the
  first query while keeping the legacy-import migration count at zero.
- Startup-warmup status cases must inspect the persisted volume state and require
  aggregate service readiness to match it; they must not assume every test machine
  can prove live USN currentness. Query-path assertions branch on that persisted
  readiness and the observed query route. A Ready volume can become stale before the
  query; journal availability alone never requires direct SQLite. A successful live
  fallback must retain its explicit stale/unready reason and healthy service identity.
  Deterministic mixed-state coverage supplies the unconditional
  `CURRENTNESS_UNPROVEN` regression guard.
- External-generation rotation coverage must prove prior-generation runtime mode,
  store/sync/fallback state, root counters, and active root are cleared. An
  uninspectable same configured store may retain the last request execution mode,
  but must re-derive its remaining status from the failed inspection.

## Source Organization

Project-owned self-test implementation must live in `.cpp` source files, with optional `.h` declarations when cross-translation-unit declarations are needed.

Project code must not introduce `.inl` self-test implementation files.

The `--commands-selftest` suite may continue to include family source files from `RedSalamander/SelfTest/Commands/Commands.Tests.Runner.cpp`, but those included family files must still be `.cpp` files rather than `.inl` fragments.

`Commands.Tests.Preferences.cpp` may include Preferences chunk files for
navigation, but each `Commands.SelfTest.Preferences.*.cpp` chunk must own a
complete anonymous namespace wrapper. A chunk must not close a namespace opened
by the coordinator or leave a namespace open for the next family include.

Source-contract guards for localized diagnostics must resolve the stable resource
ID inside the owning function or branch and check its associated control flow.
A resource ID found elsewhere in the file, or an English display literal, does
not prove that the intended path uses that diagnostic. Lexical source guards can
protect routing and branch structure, but they do not establish runtime behavior;
behavioral claims still require the relevant native execution evidence.


Stale-run cleanup given a synthetic process snapshot must also receive an explicit `CandidateRunIds`
allowlist. Tests may remove only their own uniquely named run directories; injected PIDs never
authorize a sweep across the shared live root. Disk-audit fixtures assert their own entries and
schema consistency without assuming that concurrent runs or diagnostic root entries do not exist.

A native harness in a clean package extraction accepts an explicitly configured marked test root without a
repository beside its executable or current directory. TestSupport validates that root first; it discovers the
checkout only when choosing a default drive. Absolute-root, ownership-marker, traversal and reparse checks are
unchanged. The portable PluginContractTests local-writer proof exercises this path outside the checkout. The RequiresBuildToolchain Pester fixture in Tools/Tests/RelocatedTestSandbox.Tests.ps1 also builds a native harness outside any checkout, proves scratch writes with the marked root, and rejects outside-root/ADS/unconfigured requests. It uses the selected native configuration and the shared sanitizer runtime staging. Its build log must contain zero compiler/linker warnings and errors; ordinary Debug enables incremental linking for Edit and Continue, while Release and ASan Debug remain nonincremental.


## Documentation screenshot scenarios

Application screenshots for specifications, documentation and UI reviews MUST come from deterministic
scenarios in the test harness. Static captures use the noninteractive activation guard. Explicitly
authorized interaction captures may borrow focus briefly through the existing warning and runner
desktop lease; they target only process-owned test windows and restore cursor/foreground state.
Computer Use and manual desktop screenshots are not substitutes. Captures MUST identify the scenario, theme, window size, DPI,
source/build identity and whether operation data is synthetic. Concept mockups are separate artifacts.

Every published screenshot, across all features and all specifications, documentation and UI reviews,
MUST use realistic invented fixture data wherever identifying content appears. This includes file and
folder names, paths, user/account names, email addresses, host/share names, titles and document content.
Do not derive these values from a person's files, workspace, machine or account, even if the values
appear harmless. Ordinary application labels and naturally empty fields remain as the UI renders them.
Use plausible synthetic names and paths (for example `C:\Demo\Media\Workshop\session-01.mp4`), not
`[path hidden]`, `[name hidden]`, blur, masking or other redaction substitutes. Seed the fixture before
capture; do not edit pixels afterward. Display-only example paths grant no filesystem access: actual
test I/O still requires the marked test sandbox. Record the synthetic scenario in provenance and
review the complete frame, including titles, breadcrumbs, rows, details and any visible tooltips.
Published File Operations images MUST retain adjacent provenance with the image SHA-256,
native scenario/build receipt, no-activation/synthetic-data declarations and complete-frame
review. Documentation drift tests bind the public bytes to those records. Hash/metadata
checks do not replace visual inspection of the actual identifying content.
Replace a noncompliant existing illustration through the harness before publishing it again.

`FileOps_ReviewRemediationContracts` captures dedicated private popup/Issues-pane fixtures using an
invented Workshop media folder and distinct source/destination paths, an empty owned breadcrumb store,
and no admitted operation. It verifies exact displayed and retained accessible identities and the
selected issue before saving unedited native frames. Ten documentation frames cover a running transfer,
open counting, totals-only Move,
file-only completion, paused and queued Copy, completed Copy, destination conflict, a terminal note
whose complete wrapped layout is asserted, and a selected issue. English literal text assertions
independently protect plain `Folders`/`Files` labels, `Counting…` with and without provisional counts,
and completion fractions; the existing multilingual/narrow gallery retains layout and accessibility checks.
Every failed documentation-surface assertion records the surface and observed/expected text;
failed image writes record the filename and HRESULT before returning failure.
The native layout assertions require multiple note lines, no clipped text, the
note above progress, and no overlapping action buttons. These documentation fixtures are separate from
the broader stress gallery, whose synthetic names exercise path/name layout. Do not reuse an old
completed-task card as an Issues-pane illustration.


## File Operations storage and lifecycle witness catalog

The following witnesses are normative test responsibilities, not a statement that a build,
configuration or architecture has passed them. Canonical source registrations and
`--selftest-list-cases` own selection; retained result/trace artifacts own execution evidence.
Safety sub-witnesses report within `FileOps_SafetyRemediationContracts`, rather than becoming
invented independently selectable cases. Separately registered families remain focused coverage.

| Selection | Required witness |
|---|---|
| `FileOps_SafetyRemediationContracts` | Real admission of empty Copy/Move/Delete returns `S_FALSE` with task ID zero and no new task, popup, prompt, payload or host attachment; exact sentinels and foreground remain unchanged. Same-path and hard-link Copy/Move use normal consent/refusal and exact original bytes/BLAKE3, including Copy's actual KeepBoth output. |
| `FileOps_SafetyRemediationContracts` | Recursive Local Delete uses explicit serial budgets and a named event cut after an actual ordinary child removal. Observe the removed child and closed surviving tree at the cut; cancel, retire, and prove every surviving entry's exact bytes/BLAKE3 remain unchanged. Root `Canceled`/`Retained` does not mean the already removed child was restored. Progress bytes alone are not proof of the cut. |
| `FileOps_SafetyRemediationContracts` | Locked overwrite keeps a real share-zero destination handle through retirement, proves actual replacement binding returns sharing refusal, and takes the offered exact Exists/Skip path with Overwrite withheld. Terminal `S_FALSE`/`Skipped`/`NotPublished`/`Retained`/`NotCreated` is distinct from the refused binding's sharing status. The separate native Local stage-write failure follows normal Overwrite, fails only after a positive incomplete real stage write, proves its prefix BLAKE3 and actual cleanup, then takes normal Skip. |
| `FileOps_SafetyRemediationContracts` | Deny listing an ordinary child with a real, fixture-owned DACL. Check serial Copy twice. With a pre-existing destination folder, require one AccessDenied question and an explicit Skip (task and item `S_FALSE`). When Copy has already created that child folder, offer no replay. Report the failed item and partial task. Both runs keep the source, publish the accessible sibling and leave the denied folder empty. Check one completion after worker retirement, restore security and settings, then compare the exact trees, bytes and BLAKE3 hashes. |
| `FileOps_SafetyRemediationContracts` | Host case-only regular-file rename uses real `AdmitInlineRename`; require exact new leaf spelling, original file identity/bytes/BLAKE3, normal completion and no temporary sibling. Provider controls cover a real first rename hop, controlled second-leg failure, ordinary rollback, with exact old spelling/identity/content and no unexplained temporary artifact. These controls are separate from the host-success witness. Test exact Native Move with the selected source unchanged, swapped for a same-size, same-time file and swapped for a directory. Require one completion and verify both names and identities. A source swap before conflict capture must not offer or inherit a source-removal decision. On a failed handle rename with both hard links present, a definite collision is a refusal and a lost reply remains unknown. Compare with real committed ordinary and case-only renames with lost replies. |
| `PluginContractTests` Debug object binding | Owned Local files exercise four exact-bound Rename cases. A refused case-only rename retains its original spelling. The legacy information class preserves an independent occupant and publishes to a free name. A failed report after a real case-only commit is recovered only with the exact new spelling and persistent object identity. |
| `FileOps_SafetyRemediationContracts` | Skipped unknown-axes task completion, a synthetic reducer/finalizer witness (no executor or provider runs): for a Move and a Delete, a constructed per-item `Task` stores the item-result reducer's output for a dispatched root that consumed a descendant Skip without a provider receipt, a `Skipped`/`S_FALSE` typed item that keeps its Unknown axes (Move: publication and source Unknown; Delete: publication `NotAttempted`, source Unknown), then finalizes it and records it as a completed task. Require the finalized task result `S_FALSE`, the completed-task summary text "Skipped", zero indeterminate items, and the unknown source/publication counts that still include the item. The task must not end `ERROR_IO_INCOMPLETE` with "Outcome unknown". |
| `FileOps_SafetyRemediationContracts` | Partial Move `task.result` text, a synthetic finalizer witness (no executor or provider runs): a constructed per-item Move `Task` stores a fully moved root next to a failed root, finalizes `ERROR_PARTIAL_COPY`, and `Task::FormatPartialMoveResultMessage` counts the finalized typed source dispositions (moved, kept, unknown), here `moved=1, kept=1, unknown=0`. The text must not claim "source preserved" when another root was moved. |
| `FileOps_ReviewRemediationContracts` | Distinguish the one-file answer from the matching-name rule. Give a second same-name source no stable ID. Require the individual removal choice after the independent sharing proof, withhold repeated removal, and verify Skip preserves this source and the destination. On bridge Copy without a stable ID, verify an ordinary file transfers and files with a named stream or a download marker are refused intact before a reader or stage opens. Verify different bytes, dates and sizes, including a nested pair, and check that a changed destination preserves the original. Test exact and case-only spellings in fresh case-sensitive and case-insensitive directories. Reject 8.3 aliases on either side. Protect an earlier delivery reached by its alternate leaf. Log unavailable features separately. If a changed occupant prevents publication, fail stage cleanup with a retained or unknown result. Check both originals, the exact staged bytes, one attempt and no repeat prompt. |
| `Phase10_DeferredConsentAndRecycleEscalation` / `Phase7_RecycleBinTestItemsPurged` | Inject a long-path refusal. One deferred consent and no ordinary conflict. Skip leaves that exact file intact. Check the removed short siblings and the completed count. On a Recycle-capable volume, send a short sibling through the Shell and check its journaled payload and purge. |
| `Phase7_RecycleBinTestItemsPurged` with `REDSALAMANDER_FILEOPS_RECYCLE_OVERSIZED=1` | Use a short path in the owned NTFS fixture. Confirm sparse allocation before Recycle with a logical length above the volume capacity. Require the provider size refusal, matching original identity, length and fixture marker, and zero bin entries for the original. Repeat through a mixed Recycle task. Require item-specific permanent-delete consent, choose Skip, and verify and purge the independent sibling by its exact journaled identity. |
| `FileOpsFamily_ClearflowPhase01_DirectoryMerge` with `REDSALAMANDER_FILEOPS_KEEP_BOTH_ACTIONS=1` | After the Keep both race, dispatch the completed card's Reveal action and verify the winning filename receives the destination pane cursor. Run Compare Directories over the owned panes and verify the winning path appears in the right-side differences. Preserve both original occupants and the prior foreground window. |
| `FileOps_PermanentDeleteCompletionProgress` | On a real file observe metadata-only binding, Delete binding and direct permanent removal independently. Require no file-data access, no-follow and no-recall flags, exactly one recorded removal and unchanged sibling bytes. This fixture does not exercise a live placeholder or Shell Recycle. |
| `FileOpsFamily_ClearflowPhase01_DirectoryMerge` | For a folder with nine independent files and one conflict, check the actual files, localized result and popup when only a Skip occurs, another file fails or removal is uncertain. Repeat representative cases with Notes and automatic dismissal independently on and off. Require a quiet Skip to dismiss only when enabled. An atomic folder rename preserves the folder identity and payloads and counts once. On two marked volumes, exercise a read-only Move and make legacy deletion fail after the real attribute clear. Verify both copies and no retry. In one run restore the attribute. In another inject a restoration failure and require the specific warning for the original. |
| `FileOps_NotesMetadata` / `FileOpsFamily_Notes` | Simulate recall-on-open and recall-on-data-access in a Native folder listing. Check Cancel and Download on a new name, then Cancel after Replace. Repeat Replace with enumeration-only recall on one selected file, both answers. Require no read-open attempt through the question or after Cancel. After Download require a read-open and check the bytes and streams. Leave no partial output. This fixture does not establish behavior on a live sync account. Copy 50 download markers and then another stream class. Check the extra decision, retained warnings and both phases of cancellation. During a native overwrite, fail the second named stream after the first was saved. Inspect the private stage, include any later omitted marker in the question, choose Skip and verify both originals and stage cleanup. On NTFS, independently read back user extended attributes and compare the exact name, binary value and data on both native Copy and verified Bridge Copy. |
| `FileOps_CollectedCollisions` / `FileOpsFamily_CollectedCollisions` | Real Local-to-Local Bridge directory Copy with an existing destination tree. Check that the independent file publishes before the first collected question, waiting items have created no stages, and Apply to all replays only the matching rule. Check Cancel, changed source or destination, Skip and Keep both without destination delete sharing, and the independent 512-record and 4-MiB limits. Observe the limit notice at the first question, before later notes can evict it. Exercise nested folders and selected files through the same discovery lifecycle as the worker. Check exact counts and bytes, including independent files on the native route and one pass over outstanding locks. In an existing native merge test one and four workers, Apply to all, Keep both, Cancel and ten locked sources. Repeat both native and bridge lock recovery at [10,000 files](Testing_PerformanceValidation.md) on the extended run. For 2,000 conflicts with four workers, require one early Skip answer and 2,000 unchanged pairs. With one worker and 514 pairs, require 513 skips before the read-only question and after Cancel there. Start a concurrent download question during native cap settlement. Require all 512 buffered Skips before it can be answered, then Cancel and check the counts and bytes. Require independent files before the first question, zero bridge listings, exact discovery totals, no stages before replay and no duplicate publications. For selected managed Moves, check Verify on and off, Keep both, Skip, Cancel, and a same-size, same-time destination swap. Use 300 files with ten existing targets. Prove 290 earlier deliveries and overflow of the 256-entry index. Require both the individual and matching-name actions for unchanged pairs. Replace a later destination with a different object of identical size and date. Require a new question without the matching-name rule. Verify both payloads and all retained originals. Repeat the ordinary selections at 10,000 files. Stop after a verified-size publication with Verify off. Check two moved, one delivered with the original kept and only one remaining. Repeat with Verify on and stop before readback. Require a published, unverified copy, a retained original, two verified moves and the verification-canceled caption. Require the original retained, no publication and a revision failure for the changed pair. For a deferred replacement Copy, inject disk full on a private write. Require confirmed cleanup before Retry or Cancel. Test success and repeated failure on folders and selections. Replace either file with a different object of the same size and timestamp during Retry. Check Cancel and an unknown or failed stage abort. Inject a truncated reply, conflicting facts and `S_FALSE` claiming removal. Require an unknown result, the temporary filename in Details and no Retry. Verify the private file remains and both the original and the destination keep their bytes. Count the affected file once as indeterminate, with the original disk error in Details. Account for all stages, bytes and completed files once. |
| `FileOps_CrossVolumeMoveAfterPartialPublicationStorage` / `FileOpsFamily_CrossVolumeMovePartialStorage` | Real Local Managed Move across independently identified volumes, explicit serial budget, first actual publication paused, and exact later source stage-write failure after positive real write. First selected leaf must finish `Published`/`Verified`/`Removed` with stage `Published`; later leaf must finish `Failed`/`NotPublished`/`NotApplicable`/`Retained` with stage `Removed`: verification was requested but never reached. Normal continue-on-error preserves the actual WriteFault diagnostic and reports `ERROR_PARTIAL_COPY`. |
| `FileOps_CrossVolumeMoveAclCleanup` | The owned F6 command moves from NTFS to a distinct test volume with Verify enabled. The ordinary and read-only sources allow Delete and deny attribute writes. The ordinary original disappears and the read-only original survives after delivery. Issues names the permission denial and the card counts one moved and one kept. A separate known refusal after publication exercises **Retry removal** with exact destination bytes, file ID, revision and stage-writer count. It removes the original without recopying. The case restores the surviving DACL and checks both fixture inventories. |
| `FileOps_CrossVolumeMoveMetadataDenied` | Run one owned F6 batch from NTFS to a distinct volume. Pause just before reading metadata for the second file after the first original is gone. Deny reading extended attributes on the second original while keeping its data and named stream readable. Require an Access Denied inspection result, one move and one failure, an unchanged original and stream, and no second target or stage. Restore the exact source DACL. |
| `FileOps_OwnedProductionShutdown` / `FileOpsFamily_OwnedProductionShutdown` | A private owned child reaches normal verified Copy overwrite consent, pauses after a positive incomplete host-bridge owned-stage write, and drives actual application `WM_CLOSE`, deferred cancellation, settings save and `WM_DESTROY` through natural process exit. Require the real `Copy` strategy, exact paths, persisted stage bytes/proof and production worker quiet point. A helper-level Shutdown call or killed process cannot satisfy this witness. |
| `FileOps_RepeatedNonClipboardCopyStorage`, `FileOps_RepeatedNonClipboardMoveStorage` / `FileOpsFamily_RepeatedNonClipboardStorage` | Admit two intentional non-clipboard commands with distinct task IDs. Pause the first real host-managed publication. Verify that the second waits automatically behind its exact predecessor without a prompt, discovery, publication or completion. Then release the first. Copy reaches normal Exists/Skip; Move reaches normal missing-source failure after the first real Move removed its source. Require separate callbacks, typed results, exact published occupant/sentinel bytes and file IDs, closed trees and unchanged foreground. |
| `FileOps_AdmissionBaseline` / `FileOpsFamily_AdmissionBaseline` | Measure actual UI-thread `AdmitOperation` for qualified Local, alternate-volume, test-owned-VHDX mounted-volume and available loopback-UNC routes, including mixed endpoint partitions; cancel at a real preconsumption readiness gate and prove unchanged actual closed inventories. Counter-only helper calls cannot substitute for admission. |
| `FileOps_CopyOnlyMoveRetainsSourceWithoutDestinationProof` | This renamed historical `FileOps_CrossVolumeMovePartialFailureStatus` control is Local-to-Dummy **Copy-only Move without destination content proof**. A queued admission uses a fresh synthetic Cut sequence and checks the single Copy/Cancel question, its Cut warning, the unchanged task order, and that the same sequence can prompt again after Cancel without invoking the consumption barrier. It checks normal `S_FALSE` source retention and exact bytes/BLAKE3 on both sides. A second admitted task acquires live destination proof during preparation and still makes no second decision request, retains the source and publishes exact bytes. A test-only Dummy root split also exercises a single admitted Move with a native item and a Copy-only item. Dummy reports a committed native relocation only after observing the same file object at the destination and the original name absent under its directory lock. A held Prepare control changes the captured Copy-only source root after Continue, before the worker rechecks the endpoints. It verifies refusal of the entire selection, both original payloads and an empty destination. With stable endpoints, Cancel preserves both originals and destination state. Continue moves the native item, retains the Copy-only original and publishes both exact payloads after one question. The case leaves live cross-volume Managed Move and partial publication failure to their own selections. |

Storage cuts must retain original and observed byte sequences as well as canonical BLAKE3,
exact names and file IDs where identity preservation is asserted. Fixture inventories are bounded,
closed and nofollow; an unknown sibling, reparse entry, missing proof or unresolved stage cleanup
is a failure, not permission to guess a successful result. D4 must retain zero stage/extra siblings
for locked refusal and the actual removed-stage path for its positive-write failure. Its unarmed,
nonmatching, consumed-arm replay, short-complete and empty-file controls remain independent actual
overwrite operations. No injected before-write failure or fabricated provider receipt satisfies
the positive-write boundary.

The current bounded payloads distinguish the storage witnesses: Delete's actual removed child is
4099 bytes, with retained 2053/1031/521/263-byte files; partial Managed Move selects a 131077-byte
first leaf and a `16 MiB + 4099` later leaf with a 2053-byte sentinel; native overwrite uses a
`2 MiB + 4099` source and 2053-byte old occupant; DACL Copy separates a 4099-byte accessible file
from a 1307-byte denied file; case-only rename uses 4099-byte host and 2053-byte provider controls;
owned shutdown uses a `16 MiB + 4099` source and distinct old occupant text; repeated commands
use a `256 KiB + 17` payload and 2053-byte sentinel. A size-only comparison is insufficient.

Cross-volume partial Move observes and logs the actual first published path at the gate. Source
removal is leafwise after that leaf's publication/verification; it is not a whole-tree transaction.
At the publication pause the sources are still present; after quiet the first source is removed,
the later unpublished source remains exact, the published occupant/sentinel are unchanged, and no
unexplained stage exists. Alternate-volume unavailability records a truthful skip. Qualification
of these Local C/D scenarios requires marked roots and explicit runner settings
`REDSALAMANDER_TEST_ROOT=C:\RedSalamander.Perf`,
`REDSALAMANDER_TEST_ALTERNATE_ROOT=D:\RedSalamander.Perf`, and
`REDSALAMANDER_TEST_ALLOW_ALTERNATE_VOLUME=1`, together with observed distinct volume identities.
The Safety aggregate must not acquire an alternate-volume dependency from these separate cases.

Repeated commands are not clipboard deduplication controls. First Copy is
`Completed`/`Published`/`Verified`/`Retained`; second Copy is
`Skipped`/`NotPublished`/`NotApplicable`/`Retained` with stage `NotCreated` and `S_FALSE`:
verification was requested but skipped before a stage was created.
First Move is `Completed`/`Published`/`Verified`/`Removed`; second Move is
`Failed`/`NotAttempted`/`NotRequested`/`Retained` with stage `NotApplicable` and the actual
file/path-not-found status. That second Retained axis means no mutation was invoked; it does not
assert that the removed source name exists. Both final path fields remain exact. Queue mode in
the immutable transfer options and PerItem dispatch are distinct settings. Require actual
retirement and exactly one matching callback per task without assuming callback delivery order.

Safety's production lifecycle witnesses also require real visible stopping work and a hidden
Preparing Copy to receive one global cancellation consent. While a real worker/metadata barrier
is held, cancellation must remain observable as `Stopping` without inventing completion or
altering collision bytes. Completion delivery covers all-post failures, owner-thread recovery and
a worker parked before its real return; UI pumping must stay responsive and callback/completion
application must wait for worker quiet. A separate actual Copy completion callback destroys its
secondary owner; verify one callback, exact output/source bytes, destruction of that owner/state,
and preservation of the primary owner and foreground. Pure broker/reducer and synthetic UI
controls supplement these actual paths and do not replace their storage/lifetime evidence.

The normally admitted PermanentDelete receipt-fault control supplies an intentionally adversarial
committed-but-original-retained receipt. It must retain exact original bytes/BLAKE3, seal the real
task/card as Failed with `E_UNEXPECTED`, and project the actual `task.result / 0x8000FFFF` Issues
row rather than an earlier consent row. A claimed commit or successful producer status cannot
manufacture source removal or aggregate success. This is receipt-classification coverage, not
evidence that an ordinary Delete physically removed that source.

### Admission baseline sample semantics

F7 uses selected sets of 1, 128 and 4096, clustered and alternating order for mixed routes, and
three repetitions. Each sequence contains cold admission, a complete same-route prime
admission/cancel/drain, and a warm-requested admission. Cold ingress explicitly resets the
ephemeral provider cache. Warm-requested retains prime age and actual per-call cache hits/misses:
a recent single entry is not an all-hit cache, and a prime older than the two-second TTL is
labelled expired. Inventory readback occurs after cold cancellation and after prime+warm
cancellation, so the readback itself does not age the intended warm ingress.
The preconsumption gate keeps its 60-second deadline. Success requires both the wait's
in-deadline condition result and the actual entered flag; a later gate entry does not repair a
timeout. A matching owner-thread completion or synchronized terminal task state before the
gate is a failure, reported immediately with its actual status. Failure diagnostics include
the exact task ID, lifecycle/readiness, queue and interlock waits, immutable preparation and
admission identity, and queue-locked active membership. These independently sampled facts
must not be presented as one coherent lifecycle snapshot or as proof of a timeout's cause.
Capture the foreground HWND and its owning PID/thread before the matrix. Every
sample and final cleanup require that same identity; a reused HWND with a different
owner is not preservation. Failure diagnostics retain the captured owner and the
saved HWND's current validity/owner separately, without attributing an independent
foreground change to the fixture or modifying any unrelated window.

Record schema/sample/route/op/count/order/repetition/cache tags, UI wall time, prepared plan
count/strategy, prime age and UI-thread TLS counters for route facts, legacy capabilities,
transfer-peer/descriptor/local-route work, real volume-path/name APIs, root/GUID buffer allocation
count/requested bytes/capacity and hits/misses. End the UI sample at return from actual admission;
argument preparation and independent worker activity are excluded and independently checked.
Do not infer an allocation/performance improvement or non-regression from instrumentation alone.

The guarded Local route-observation Debug controls use synthetic volume metadata
and real owned kernel handles. They verify exact following-open access/share/flags,
GUID and mount agreement, failed and oversized final-name fallback, endpoint and
mount changes, failed re-resolution, TTL expiry, UNC bypass, unavailable-GUID root
fallback and repeated early-exit handle cleanup. They do not qualify native remount,
SUBST or SMB behavior or production admission latency. F7 native route/byte controls
and the unchanged five-process Release R0e timing gate remain separate obligations.

Buffer controls reuse the Local provider's storage-probe Debug hooks. Require one
real wrapper call for a complete short mounted root, one bounded retry for a long
root or successful one-short output, exact GUID identity, and unknown results after
persistent or oversized output failures. The native admission matrix still uses the
actual APIs and checks the resulting endpoint partitions and unchanged byte/hash
inventories. Stack-output savings do not imply that every input or returned string
is allocation-free.

Mounted routes use only the test-owned VHDX volume that an elevated `Run-AllTests` created,
proved and mounted inside the current run (see the sandbox rules above); mounting a real user
volume, such as the alternate D volume, is forbidden. F7 never mounts or unmounts anything. It
validates the handed-off mount with `TestSupport.Tests.OwnedVirtualDisk.h` and fails, rather than
skips, when the hand-off is not exactly that volume. Without a hand-off the six mounted routes are
logged as one `test-owned-mounted-volume` skip carrying the harness reason, never relabelled as
measured passes. Each mounted route seeds and inspects only the owned C case and its own case
directory on the test-owned volume, reached through the run-owned mount; it is not a mocked API
result, SUBST or junction substitute. Prove the case still resolves to the owned volume GUID,
endpoint/profile qualification distinct from C, and selected-item partition ownership. Every F7
run first executes unelevated refusal controls for the hand-off gate: a foreign GUID, a drive
letter or second access path, a physical bus, a plain directory, an unmarked parent, a non-NTFS
volume, a foreign mount path, a malformed GUID and the live primary volume must each be refused.
A failed F7 keeps its mounted case directory; the harness then keeps the VHDX detached in the run
(stage `detached`), and F7's retained-witness log line says the mounted path lives on that disk.

### Owned child close and failed evidence

The shutdown child's exact role/case, nonce, PID/parent PID, marked run and owned paths form its
close authority. The ordinary parent cannot arm that child-only authority. The child must retain
actual stage path/positive incomplete byte count/prefix BLAKE3, unchanged original destination and
source/sentinel closed tree at the hold, responsive heartbeat and real `Stopping` cancellation.
After release, require actual `Canceled`/`NotPublished`/`Retained`/stage `Removed`, exactly one
completion, successful owned settings save, quiet-before-destroy receipt and natural zero exit.
The parent reads the external exact tree only after the child exits and preserves bounded
stdout/stderr/process/close receipts. Timeout, kill, wait/capture failure or absent teardown proof
is a failed retained witness, even if an output file exists.

The child run ID preserves the native harness's parent-PID field. After natural exit, retain the
whole child run beneath the parent's suite artifacts by one same-volume directory rename, with
the original directory identity, marker authority and reparse-free parent chains verified. Never
move a possibly live, timed-out or killed child's tree. This retention precedes stale-run audit or
cleanup. Reacquire the parent main-window owner and provider after message pumping; earlier raw
owner borrows are not valid lifetime evidence.

`Tests/TestSupport/TestSupport.Tests.ChildProcess.h` owns child-only Unicode environment overrides. Empty overrides
retain default inheritance. Nonempty overrides must preserve inherited Windows drive pseudo
variables, resolve keys case-insensitively, reject malformed/NUL/duplicate override keys, retain
empty values and emit a bounded sorted double-NUL block with `CREATE_UNICODE_ENVIRONMENT`.
No parent environment mutation is allowed. `SettingsSchemaTests` owns the pure builder and actual
child inheritance/override/malformed-launch controls; the D10 child exercises that helper in its
normal application close route. Its kill-on-close job is containment, not normal-exit evidence.

Every failure path must release owned gates, establish worker/task retirement or hard-join its
isolated owner before borrowed callbacks, configuration, environment arms or files unwind, and
restore case-owned settings/security when safe. Preserve failed actual values, bounded inventories,
diagnostics and governed scratch after retirement; successful cleanup must not erase a failed
witness. Retained-failure disposition must stop further same-process/repeat work and reject reuse
until reviewed. Partial result artifacts, skipped capabilities and a green compilation do not
establish broad runtime, architecture, sanitizer, performance or Full qualification.

## File Operations queued admission and Safety contracts

The exact no-activation `FileOps_IdentityInterlockWaiting` case holds two distinct invented destination filenames in one
identity-unavailable domain at the real `EnterOperation` boundary. Thirty-two Start now requests
must retain Waiting and its identity-limit reason, without starting discovery or mutation. Separate
release/cancel controls require prompt retirement and clear the reason. The fixture records
`FileOps.SelfTest.IdentityInterlock.StartNowUs`. Its English/French waiting-card matrix covers the
wrapped explanatory text, accessibility, absent Start now and Skip counting, suppressed counters,
and removal of the reason and restoration of counting controls when the same card becomes running;
existing frame measurements remain in force.
The same exact case validates the shared file budget at 1, 2, 4 and 16, live increase/decrease,
pending-exclusive fairness, cancellation and permit teardown. Indexed new-file scope controls
also admit an unrelated native-only rename while all four data slots are occupied. They
retain equal-name, alias, existing-target and folder conflicts, and compare indexed/pairwise
results with a 4,096-file scaling witness. Real owned local copies and managed moves simulate
unsupported destination-parent IDs, exercise multiple jobs and multiple files per job, require
a peak no greater than the shared target, and check exact content and source cleanup. A fifth
one-file job must wait without counting and cannot bypass the limit through Start now. The
waiting-card gallery also covers capacity and exclusive reasons in English/French. All paths
are invented sandbox fixtures; no desktop input is required. These controlled setting-one/four
witnesses measure scheduling, not network/NAS throughput.
The local test provider's `REDSALAMANDER_FILEOPS_BIND_DIRECTORY_IDENTITY_UNSUPPORTED_PATH`
control isolates unavailable directory IDs from regular-file authority. Managed Move positive
controls require full publication and exact source removal in that mode. The all-path-binding
unsupported control also succeeds when the provider still supplies operation-owned publication
authority. Binding support and publication proof are separate capabilities. `R3_3_PublicationFaultMatrix`
owns the refusal controls that retain sources when actual publication/verification proof fails.
The historical `R4A02_RunConcurrentSameDestinationStaysSafe` filter now verifies that conflicting
transfers queue and preserve both complete result sets, with no concurrent-transfer bypass action.
The direct admission witness also rejects stale concurrent consent for this pair.
It requires neither desktop input nor a desktop lease when selected exactly in the FileOps-only
runner without proof injections. Broad selections and proof injections retain the normal lease.

`FileOps_QueuedAdmissionContracts` runs without foreground input. It exercises canonical private
admission with captured provider context, options and clipboard provenance; rejection of an explicit
mapping outside the destination must leave the prior envelope, task set and provider objects intact.
Its Move breadcrumb checks cover same-path replacement, identity/phase/serializer refusal, wrong
store ownership, injected write/publication failure and byte-exact rollback. Private local-provider
execution witnesses cover cancellation between durable Move replacement and selected-view publication,
and replacement of the source object both before candidate preparation and after destination commit.
The selected view, persisted Move destination and retained source authority must remain coherent; a
replacement source must never be copied or removed. These witnesses use private sandbox files and
the real preparation/queue/transfer paths, without foreground input.
Hold the presentation clock still. An actual capacity wait must reveal a card. Behind
an unanswered conflict, count two serial successors, then one, then zero. Exclude a
paused task and a parallel capacity wait. Check the visible and announced count, stable
focus and exact bytes after Skip and Cancel release the queue.
Pause a three-file Move after binding the first source. Cancel without pumping the owner queue and
verify the worker exits before binding the next source. No scopes are published, no decision or
queue slot remains, all three original payloads survive and the destination stays empty.
Also stop after a readiness failure has won but before the worker posts completion. Both
`E_ACCESSDENIED` and an unsolicited `ERROR_OPERATION_ABORTED` must stay failures on the card
and on every unstarted item, with the original bytes intact.
An exact-admission-key pause immediately before the final source check exercises replacement after
the early transfer guard for Native Move, bridge Copy, native Copy and DirectoryShell publication.
These witnesses close the host wait boundary; they do not establish atomic execution inside a
provider's pathname-based ABI.
A destination change that overlaps an older prepared Move publishing the same name MUST raise the
overlap consent with the destination-change flag, the requested destination and Cancel as Escape;
the Escape answer (Keep current destination) MUST keep the original selected admission and task,
mutate nothing and publish the task's "Destination unchanged" notice, as must a stale request and a
worker refusal; its recorded accepted decision MUST carry the flag and format as Keep current
destination for the Issues pane. A busy choice made while a change is pending MUST publish the
notice, and that change's durable commit MUST clear it. The Safety contracts check the popup side
with a synthetic no-activation popup: the label, UIA name and Escape binding read "Keep current
destination", the question names the requested destination, the waiting card shows the notice and
announces each new refusal once, a short refused name is painted whole and a name too long for the
card is painted middle-abbreviated on one line (the sentence, the name's start and its extension
kept, the painted text fitting its region, the exact text still on the region), unchanged frames
reuse the fitted notice without measuring it again while a narrower card fits it again, and the
initial-admission consent keeps "Don't start".

The queued-admission case also replays a drained, nonzero clipboard-ready payload token against a
pending task through the real FolderWindow message route. It MUST leave the admission blocked,
then allow its actual valid token to run the release barrier exactly once before mutation.
The fixture MUST join before pumping owner-thread completion, dismiss only its own retained result,
and prove it leaves no active task or registered popup for the following same-process families.

`FileOps_SafetyRemediationContracts` runs without foreground input. Its popup shortcut fixture sends Ctrl
and Alt key transitions to the owned DxUi host. It checks that modified Space leaves Cancel untouched and
that plain Space works after the modifiers are released. The popup reads those routed modifiers while the
activation blocker is active.

The same case tests the production conflict
broker's generation, one-shot acceptance, placement checks, event reset, spurious signals and
concurrent submitters. Its pure result-reducer matrix and real dense-task/provider fixtures cover
Copy/Move/Delete cancellation before and after possible mutation, missing or null terminal receipts,
known receipts, explicit unknown/malformed receipts, and explicit/partial Skip classification.
The pure matrix also rejects contradictory known no-commit/source-absent and no-commit/stage-Published
receipts across all three operations, HRESULT and Skip/cancel combinations, with preparing controls.
The actual BulkItems callback/dense finalizer independently covers both contradictions and a valid
no-commit control across success/Skip/error/cancel statuses, with and without later task cancellation;
its contract-violation assertion uses the shared provider recovery classifier.
The dummy-provider mutation witness cancels during the provider's post-mutation throttle and proves
that missing callbacks leave storage truth unknown. It does not infer a provider's mutation outcome
from its aggregate cancellation status.
Clean Copy no-op controls distinguish successful completion from storage mutation. The pure matrix
accepts exact `S_OK`/known non-commit only for Copy with a retained original and clean stage; destructive
success/non-commit, `S_FALSE` without Skip and unresolved cleanup retain their existing classifications.
Real Local executor/bridge and separate producer/callback/finalizer controls cover empty and existing
directory trees at serial/parallel concurrency, with existing sentinel and newly published destination
controls. The executor's exact bridge facts and the producer's actual typed receipts are asserted
separately; neither seam fabricates the other's callback or receipt. The asynchronous
`FileOps_CopyMergeIntoExistingFolder` case also collects the real completed-task summary: a clean
no-op is `Completed`/`NotPublished`/`Retained`, labelled `Copied`, with no prompts or diagnostics and
unchanged sentinel bytes.

The same case drives the real Issues HWND through hidden, minimized, shown and restored states,
checks zero background projection/timer work, unchanged-revision reuse, stable selection and row IDs,
and immediate fresh rows on showing/restoring. Pure correlation checks cover every problem/decision/
result arrival order, cached-choice labels, conflicting and malformed choices, duplicate empty labels,
and separate prompt generations on the same task. Its separate synthetic popup exercises Text/Copy/Close
path-detail targets, retained text/selection/caret, UIA text semantics, resize/theme reconstruction and
Escape closure under the no-activation guard. Injected native-focus ownership observations cover the
restoration policy without acquiring desktop focus; active foreground interaction remains a separate
explicitly authorized fixture.
Issues selection coverage also uses the actual row SelectionItem provider to clear and restore
selection, preserves programmatic selection across an append, and clears every detail field when
the selected stable row is removed. Parallel Local Copy controls MUST check typed whole-item
publication/source/completion truth as well as destination bytes and prompt counts, including both
one-shot and apply-to-all overwrites into an existing directory.
The real staged-copy fixture also injects promotion failure and unknown cleanup in a recursive
worker, proves the exact child's progress callback runs off the calling thread (worker stream zero
is valid), and checks both a no-commit merge and a merge with
a published sibling. Continue-on-error drains all children independent of worker order; exact bytes,
the original source, the Unknown stage axis, and cleanup of the intentionally retained artifact are
required. Debug object-binding controls separately cover root publication with descendant debt,
uncertain publication alongside a proven commit, and isolation between selected roots.
The recursive parallelism matrix also checks indexed, exactly-once bulk Local Copy/Move receipts
with concurrency explicitly set to one and four. A successful first root MUST NOT contaminate a
second root's known non-commit or Unknown cleanup stage. The fixtures retain exact source and
destination bytes, fault-hook observations and explicit cleanup of their private trees.
Local Native Move controls also remove a source after the dense host result builder crosses its
mutation gate and before the real provider call. The actual callback/finalizer must report an
indeterminate item with unknown source/publication, without Retry consent. This seam does not
bypass the normal executor's earlier exact-source guard or claim to exercise that race directly.
Direct single-item and indexed bulk controls exercise
missing-source validation without operation control, preserving a successful sibling and a known
existing-destination refusal at concurrency one and four.

Generic Find Files UI fixtures use the scan backend so their idle waits measure UI settlement rather
than a cold whole-volume index seed. Dedicated service/index/fallback cases retain their backend
assertions; the missing-service indexed control uses the existing test-only traversal-seed hook.
Every bounded Find UI idle wait reports worker, settlement, refresh/timer and backend/phase state
on failure. This fixture isolation does not claim to improve production cold-index startup latency.
Header-input fixtures MUST convert snapshot DIPs to client pixels through the canonical mouse helpers,
hit-test the intended logical column, and prove an intermediate order change. Restored descending
sorts must exercise the complete descending/none/ascending/descending cycle before checking the
restored order, layout and exact selected path; a missed click cannot satisfy the sorting proof.

Commands' `cmd_pane_fileops_routine_and_with_options_commands` covers the destination shown over
Preview and the direct folder-tab route. Hold a real 128-file F5/F6 selection in Preparing
before the first plan. Cancel and check every original and item receipt. Navigate the destination
pane before releasing Copy and Move, then compare every byte in the intended folder and verify
the newly browsed folder is empty. Replace the first file with a marked directory before
releasing a fresh Copy. It must remain untouched, with no destination entry for that name.
Also replace the destination with another ordinary folder while Preparing. Require a revision
failure, no attempted publications, all sources intact and neither folder receiving any files.

Commands' `cmd_pane_clipboardPaste_uses_preferred_move_effect` also pastes a file into its own
folder. Copy must complete with one renamed sibling and preserve both existing files. Move must
show the admission refusal before creating a task. Verify the closed folder inventory, bytes
and the unchanged Cut clipboard sequence, source path and Move effect.

Commands' `cmd_pane_fileops_completed_group_and_navigation` checks the first collapsed frame.
It counts tooltip controls owned by the Completed-group status badges, checks that each badge has
informative accessible text, and verifies that the clean tasks leave the hosted accessibility tree.
The mixed fixture counts two deliberate skips and one success in the quiet group. Collapse and clear leave the failed card and live neighbor accessible.

Commands' `cmd_pane_fileops_conflict_rejects_stale_same_task_presentation` retains UIA actions from
prompt A, publishes B on the same task before redraw, and proves that old primary/overflow/scope and
Escape bindings cannot decide B or hide its window. After B redraws, retained A inspection providers
must leave both pane paths, focus and B unchanged. Pending-navigation coverage also
exercises an in-flight A inspection superseded at enumeration settlement: its authorized parent
navigation remains, while late selection, focus handoff, popup return and changes to B are refused.
The existing popup failure-surface guards
inject each of the three native-child creation failures and both button-hook setup failures and
verify complete rollback and retry.
The alert-dialog journey retains providers and queued actions across replacement presentations and
HWND teardown/reuse, rejects stale identities, and verifies that fresh providers still work.

`Phase5_DiscoveryCancelReleasesSlot` exercises the real queued destination menu through its UIA
Invoke action. It waits for the asynchronous admission result, verifies the unchanged task identity,
queue order, mode and speed, then checks actual Copy and logical clipboard-Move output bytes only
under the accepted destination. The Move witness also checks one-time clipboard admission and
same-identity durable-record replacement; it does not modify the Windows clipboard. Failed or stale
menu choices must leave the prior selected admission unchanged. These are separate integration
gates; passing the private component alone does not qualify menu dispatch or product execution.
The historical Commands durable-lifecycle case keeps
its separate foreground-owned UI projection coverage.

`FileOps_VisualGallery` is an explicit opt-in File Operations case. It is excluded from the ordinary
phase order and accepted by exact case selection. It injects presentation snapshots into the real
popup, reuses the engine conflict-action policy, captures owned menus and the custom speed prompt,
and exercises the graphics-independent fallback. It performs no provider transfers. Its synthetic
rates and receipts establish rendering coverage, not engine correctness or performance.

The canonical capture helper is `Tests/TestSupport/TestSupport.Tests.WindowScreenshot.h`. It captures the complete
process-owned HWND, including DirectComposition and window chrome, through Windows Graphics Capture
and writes PNG through WIC. Its owned capture/readback device uses WARP; it still observes the actual
application-composed HWND and does not change the application's rendering device. It rejects foreign, hidden or minimized windows and output paths outside
the marked test sandbox. Frame readiness is event-driven and bounded. Missing capture support is a
failure, never permission to substitute a desktop screenshot or a partial renderer layer.
The helper MUST initialize and balance Windows Runtime use in the calling thread's existing
STA/MTA; COM-only initialization does not meet that API precondition. Capture objects and
event registrations MUST be released before the matching runtime cleanup. Failure diagnostics
record the API stage and the process's session, window station and desktop.

Speed-dialog layout captures requested by the modal interaction worker MUST prepare and restore
the canonical admission scope through the prompt's synchronous test command on its owning UI.
Only USER32 admission/restoration may run inside that input-synchronous handler: WGC/COM capture
stays on the worker while the modal UI pumps. The worker MUST NOT change window styles.
Every layout capture retains its success/geometry assertions, rejects direct worker admission,
requires APPWINDOW eligibility with every other style bit preserved, and verifies exact restoration.
A missing/destroyed prompt or unhandled admission command is a failed capture.
All data-bearing speed-prompt test commands MUST use `SendMessagePayload` and
`TakeMessagePayload` with the actual receiving HWND/message/type, plus an embedded
operation check before accessing fields. Shared responses publish completion with
release/acquire synchronization. Only Confirm/Cancel define a zero-payload close route.
Initialize payload ownership during `WM_NCCREATE`, and fence/drain it and restore active
admission before forwarding `WM_NCDESTROY` to DxUi: the host handles that message.
The native speed-dialog case rejects empty, forged, wrong-type and wrong-operation
requests without mutation, covers every capture path including the short locale view,
and closes a prompt with admission active. Exactly one successful pre-destruction
retirement and no failed restoration are required; existing modal lifetime gates remain.

Capture-item admission temporarily adds `WS_EX_APPWINDOW` to an owned modal or non-activating/tool
fixture that lacks it, including an ordinary owned dialog with neither NOACTIVATE nor TOOLWINDOW.
Windows Server rejects an otherwise ineligible HWND with `E_INVALIDARG`.
Only the owning UI thread may prepare or restore that admission scope, preserving
`WS_EX_NOACTIVATE`. Direct UI capture restores the borrowed bit before frame capture;
cross-thread capture requires the owner to prepare the scope and pump until capture objects
are released and completion is acknowledged, then restore it. A UI-launched capture worker
must retire through its joined/bounded timeout cleanup before that restoration. A modal
interaction worker acknowledges capture completion only after the synchronous helper returns.
Restoration failure
fails the scenario. The helper never changes the console session. Lifecycle, documentation,
in-flight and STA/MTA playback witnesses assert exact extended-style restoration; pixel,
layer, foreground, ownership and timing assertions remain mandatory, including negative-color controls.

ViewerSpace lifecycle fixtures fit their 1200 by 720 DIP target to the current monitor work area.
The analysis-visibility, exact lifecycle state, no-activation and complete-layer pixel witnesses remain mandatory.
`REDSALAMANDER_VIEWER_LIFECYCLE_TEST_SMALL_WORKAREA=1` restricts only the owned fixture to a 1024 by 680
DIP subset of the actual work area for a deterministic small-desktop control; it never changes display settings.
This keeps the required analysis panel representable at the current DPI. The real work area still bounds the fixture.
Capture failures record their API stage and actual witness/frame bounds; fresh child failures record the exit code.

The ViewerSpace disposal-close capacity fixture first holds only the retired model until a fresh
display generation, layout and presented generation publish. It then holds layout callbacks and
completes one resize publication to establish exactly two retained disposal owners. Preparation,
cancellation and pre-Close barriers require stable published generations, exact charged bytes and
no hold completion or expiry. `ViewerSpacePerfDebugSnapshot.refreshDisposeBytes` observes submitted
and awaiting-submission disposal storage separately from pending `layoutCancellationOwnedBytes`.
The existing 30-second hold fail-safe, 100 ms Close budget and callback/device lifetime assertions
remain unchanged. Failed capacity setup or any hold expiry invalidates the Close timing; see
`Specs/Plugins/Plugins_ViewerSpace.md` for the hook and accounting contract.

Known layered fixtures SHOULD supply `WindowScreenshotColorProbe` witnesses for their distinct
render layers. Probe rectangles use client pixels mapped against the captured extended-frame bounds;
color tolerances and minimum populations avoid depending on a single antialiasing pixel. The helper
returns the observed populations and preserves a rejected PNG. A rejected frame requests an owned,
non-activating repaint while WGC is active, bounded to three frame attempts and five seconds per
event wait. Persistent mismatch fails with `ERROR_INVALID_DATA`. Client-region probes require the window's
UI thread. A `wholeFrame` population witness ignores client bounds and checks the entire native frame;
it may run on another thread of the same owned test process. Its retries schedule repaint without
synchronous cross-thread painting. Mixed probes still require the owner's UI thread. A passing region
or population does not prove every label fits; inspect all published images.

The File Operations confirmation gallery MUST wait for a visible, laid-out, opaque paint,
then require theme-qualified close-glyph pixels in the recorded close-control rectangle.
An earlier paint count or successful PNG encoder alone cannot qualify these captures: an
observed September 23 run returned success for twenty black confirmation images. The
shared bounded capture retry handles stale frames without activation; persistent mismatch
fails the gallery and retains its diagnostic image. The trace records observed/required
pixel counts and the capture HRESULT. This witness detects a missing confirmation layer;
it does not replace review of the message, choices or action labels.
The composition-backed confirmation fixture additionally requires an attached presentation host
and a prepared frame, and checks host/frame/backdrop release after each cancellation. A thin
96-DPI antialiased glyph may contain few exact-color pixels: set scenario-specific tolerance
from observed visible pixels and verify the retained missing-layer negative control still fails.
The September 23 close witness uses tolerance 64/channel and minimum four pixels. Retained
96-DPI blue/amber glyphs each match 21 pixels; the old blank frame matches zero for all three
severity colors. This permits diagonal antialiasing while retaining a negative control.
The adaptive confirmation gallery also validates wrapped option/action metrics, all-option
reachability, footer hit isolation, short-host fallback, resize/scroll clamping, and 32 unchanged
layout reuses at 320/480/920 DIP. In addition to 920×620 and 480×620 views, 480×320 Copy/Move fixtures MUST establish nonzero overflow and capture both top and scrolled states. A gallery containing only fitting layouts does not qualify scroll clipping.
Direct model/message checks are synthetic and do not qualify native keyboard, UIA or AT.

A passing close-glyph witness cannot rule out a partially rendered surface; every new geometry/theme still requires visual review.

`cmd_pane_fileops_popup_throughput_disclosure` requires French foreground/background pixels in the
legacy throughput label while capturing the hosted graph/actions, and includes an absent-color
negative control that must fail while retaining its PNG. Capture metrics expose both populations.
The same fixture captures open discovery at 480 and 760 DIP with genuine French resources, long
source/destination paths and exact discovered/processed counters. Its semantic assertion requires
the French grammar-bearing resource and rejects the embedded English `so far` sentence; the capture
still requires legacy foreground/background witnesses and does not convert visible clipping into a pass.

The throughput external-reload fixture must distinguish each card's remembered expanded state
from its painted summary visibility. Exercise a short owned viewport while holding the normal
interactive-sizing state, then scroll an appended card into view before asserting its visible
summary. Existing cards must preserve their state, new cards must adopt the externally reloaded
default, and reload/painting must leave the pending-settings-save generation unchanged.

Clipboard preservation preflight admits bounded GDI bitmaps as well as byte and
stream carriers. All admitted byte buffers are copied independently, including
HGLOBAL media whose release owner can still change the original allocation.
Bitmap snapshots own independent native handles and compare a canonical header
and 32-bit RGB pixels after source replacement/destruction; CF_BITMAP's reserved
high bytes do not carry alpha semantics. The non-mutating
`cmd_pane_fileops_clipboard_snapshot_medium_contract` exercises synthetic bitmap
and shared HGLOBAL/stream backing invalidation without replacing the desktop clipboard. Directed
OLE roundtrips additionally retain publish/flush and restoration HRESULT metrics;
passing the owned-object contract alone does not qualify those OS interactions.
Read-only OLE queries may encounter CLIPBRD_E_CANT_OPEN from concurrent desktop
readers even after a successful flush. The fixture retries only that error, at
most three attempts separated by the canonical bounded quiet wait, and aborts
if the owner/sequence changes. Unsupported media and other errors return
immediately; persistent contention stays failed. This never retries publication
or a product copy command. Fault injection covers transient recovery, immediate
permanent failure and the persistent-lock bound. Native seeds are valid CF_HTML
and PNG; the PNG must decode through WIC to its expected pixel before publication.
Flush materialization separately retries only CLIPBRD_E_CANT_OPEN, at most three
attempts with exact current-object/owner checks before each attempt. It never
repeats OleSetClipboard. Native fault injection distinguishes simulated contention
from real lock metrics, proves persistent failure retains the object, and exercises
bounded recovery before exact readback. Throughput capture repetitions have distinct
directories; focus witnesses use current provider geometry after focus/reveal and
message pumping, with unchanged pixel thresholds.
Directed OLE publication/flush reuses `WaitForClipboardQuietForSelfTest`, checks
that the object remains current before flush, and verifies snapshot sequence
stability before mutation. Track the owner window and sequence of each admitted
fixture publication, including OLE materialization and path Ctrl+C. Recheck that
generation after waits/readback and before subsequent copies or cleanup; process
ownership alone does not authorize restoration. Before flush, reader-triggered
delayed rendering may advance the sequence only while OleIsCurrentClipboard still
confirms the exact fixture object and its publishing window remains owner. A path
copy must produce a new generation, so an unchanged prior value cannot pass.
Cleanup leaves an unchanged
original alone when the fixture never published. An unexpected generation causes
a failed gate and preserves the newer contents, including changes from another
window in the same process. These checks detect interference but do not provide
an atomic Win32/OLE compare-and-publish guarantee. Focus/cursor cleanup still runs.
A failed native restore remains a failed gate.

Conflict inspection fixtures returning from failed enumeration must await a new
successful owner settlement and exact selection before testing selection reentry.
Visible cached item names alone do not establish completion of the new visit.

The focused runner command is documented in `Tests/README.md`. Runtime PNGs and the TSV scenario
manifest remain under the owned run's `artifacts/selftest/last_run/fileops/visual-gallery` directory.
Reviewed copies may be published into the requested spec/documentation folder, with a provenance
manifest and explicit coverage gaps. Screenshot inspection does not replace interaction, UIA,
assistive-technology, native DPI/locale, real-provider or performance qualification.

`FileOps_VisualGallery` loads French resources, exercises every enumerated physical monitor at its
actual native DPI, and records its work area. It includes long French paths, live confirmation overlays
with safe cancellation, populated/selected/scrolled Issues views, destination history and recovery menus.
These are synthetic presentation/diagnostic fixtures, not provider execution receipts.
The running Delete fixture checks the expanded item-rate plot and its disclosure. It verifies the localized
items-per-second text in the graph label and in the accessible Name and HelpText of the rate row.
The mixed-state footer fixtures combine running, paused, stopping, waiting, counting and decision states.
At 480 DIP the French summary must wrap and the Queue control must keep its hit target in both the
expanded and footer-only popup.
The elapsed Preparing fixture seeds its preparation clock and checks the short chip and the fallback heading.
The determinate Copy fixtures certify the byte total. For zero-byte Copy they also publish known copied and
discovered file counts. The transition fixture places a queue-paused task before admission and checks that
its compact card hides the throughput graph.

Static long-path detail captures invoke the real read-only TextField's PageDown
handler directly through an `ENABLE_TESTS` hook. They preserve native focus and
foreground, exact document text, selection and the requested logical detail
focus across physical monitor moves. They do not claim routed keyboard input or
native text focus: the pinned text host may defer that focus until the popup
already owns both. Protected Commands and the exact FileOps_VisualGalleryInteraction
case independently exercise routed PageDown, Tab and native text focus. The scenario
manifest labels control-handler captures explicitly.

On each native display, the gallery also traverses the hosted raw UIA fragments with bounded node
and sibling counts, including offscreen descendants. The scope control must occur exactly once as
a Checkbox with Toggle Off/On for unchecked/checked scenarios, and be absent during metadata loading.
An empty or unnamed tree cannot prove absence. Preserve each `ScopeProviderWitness` observation;
provider inspection alone does not establish Space/pointer dispatch or external assistive technology.
Synthetic gallery conflict prompts carry deterministic nonzero generations before the normal
renderer publishes hosted bindings. Zero remains invalid; gallery witnesses must inspect the current
generation-qualified identity instead of bypassing the production generation fence.
The same bounded traversal verifies informational scan-status rows at 480 DIP in French:
15 present and eight absent scenarios per monitor, including retained terminal scan counts,
an empty-path display placeholder, and long paths with surrogate pairs and combining characters.
Require measured paint within the card, cluster-safe abbreviation when needed, complete tooltip,
exact UIA Name/HelpText, and the exact copy value for nonempty paths. A `.` placeholder is
read-only and nonfocusable. Two identical redraws must not increment scan measurement count,
and retained scan layouts must stay within the current snapshot slots. Preserve every
`ScanStatusWitness` observation and review the captures;
a successful PNG export alone does not establish unclipped text.

Waiting-card coverage measures painted body/action separation and full path/control bounds at narrow
and wide French layouts. Phase changes retain the same HWND/task and animation history, including
running, user pause, admitted Queue-mode pause, admission waiting, optional row changes, and collapse
and expansion of waiting/running cards, plus one/four/one active stream rows. First/intermediate/settled
frames run with ordinary motion enabled; replacing the fixture through a setter that clears animation
history cannot establish transition correctness.
Observe these animation transitions between message batches capped at 16, keeping the existing
1500-ms wait budget. The settled predicate and final assertion both require at least two frame
observations; record elapsed milliseconds and dispatched-message count with the fit verdict. A
successful settled flag with only one observed frame does not qualify intermediate geometry.

Finished Verify On fixtures cover a successful Copy that verified nothing (in every theme) and a collapsed
popup with Copies verified at 100%, 25% and 0%. Each card's hosted bar value, its verification-half marks
with the outlined remainder, and its compact label (`100 %`, `Vérifié à 25 %`, `Non vérifié`) must match
literal expectations; preserve each `VerificationHalfFit` observation.

Issues fixtures include legacy missing facts, accepted-but-pending decisions, failed replacement,
published-but-source-retained Move, cached scope, selected-task removal and reappearance. Error-severity
results arriving before the original problem must not own the Problem field. Invalid typed references
cannot fall through as legacy diagnostics. Separate history-cap fixtures use a private settings/state
with a small retained limit and normal enqueue/collection, verify selected-row eviction, and reintroduce
an identical observation with a new row identity. Its constructor uses an empty, owned Move-breadcrumb
test root while the engine is idle; logging remains inside the governed unified test settings directory.
Task-removal coverage alone does not establish history-cap eviction.

`FileOps_VisualGalleryInteraction` is a separate exact-case, opt-in foreground lane, also excluded from
the broad phase order. Only that exact FileOps case may omit `--selftest-no-activate`; it also obtains
`RequiresInteractiveDesktop`. The existing `DirectedSelfTestInputWarning` appears before activation. Its
`TryActivateOwnedWindow` requires a visible warning and a target on the calling process/UI thread;
foreground queue attachment is scoped to activation. Input is refused when the target lacks foreground
ownership. The case records Tab/Shift+Tab focus identities, real hover, pointer-down capture and a
same-HWND monitor round trip. `dpi-focus.tsv` records actual DPI before and after each hop, the exact
focused action, its retained-control focus flag and native focus ownership. Losing any focus witness
fails the case. `native-dpi-qualification.tsv` separately records whether both native 144-to-96 and
96-to-144 transitions occurred. Other monitor arrangements remain usable for interaction captures but
leave that qualification pending; I26 acceptance requires the complete transition receipt. Screenshot
evidence is not full assistive-technology qualification.

The protected path-detail phase uses the long Unicode UNC presentation fixture in that same popup.
It requires actual hosted TextField focus and owned native focus/foreground before routed PageDown,
then checks viewport movement with exact unchanged read-only text. It moves the same HWND across
physical monitors and back, preserving the exact text, interior nonempty selection and caret and actual
text/native focus. `path-detail-native-dpi.tsv` retains each observed hop; the separate
`path-detail-native-dpi-qualification.tsv` requires both 144-to-96 and 96-to-144 transitions for this
sub-gate. Text hops cannot qualify the action-focus receipt. Escape restores the exact originating
path row before the existing action, hover and pointer checks resume. Static captures qualify only
control-handler scrolling and requested logical focus while preserving the foreign native focus.

Static gallery placement lowers the window without activation. After the text-focus witnesses and
Escape restoration finish, the protected lane may restore the owned window's z-order once through
the existing warning-gated activation helper, only while native focus and foreground are still owned.
It must not reactivate during a focus-preservation witness or recover a foreign pointer target by
stealing focus. Pointer diagnostics retain button/client/window bounds, the translated screen point,
hit HWND/process/thread/class and warning identity. Before recording coordinates, the protected
fixture waits for no pending/active layout motion and three unchanged window/button observations
while native focus and foreground remain owned. Any observed ownership loss ends that attempt;
later recovery cannot admit pointer input. It makes two distinct interior
pointer movements, verifies their actual cursor positions and native mouse-message delivery, and
requires the retained button's real hover state. Synchronous diagnostic snapshots copy the retained
hit identity/bounds, enabled/visible/hover state and capture identity; no borrowed control survives
message pumping. Failed coordinate conversion or foreign hit ownership blocks input; cursor position,
the fresh button bounds, pointer hit and native/foreground ownership are checked again before mouse-down.

The original V55 protected run retains the complete recorded 144-to-96 and 96-to-144 transitions;
V65 carries that evidence with its original identity. This qualifies the recorded monitor arrangement
only. Native 192-DPI and external AT remain separate.

The File Operations documentation gallery also includes mixed running, queued, conflict and
open-discovery summaries (`116-footer-wrapped-summary` and `117-expanded-wrapped-summary`).
At 480/760 DIP on each physical monitor, it measures the actual DirectWrite summary, checks
that the narrow French text wraps, checks containment and separation from all visible commands,
and retains `FooterSummaryFit` diagnostics and actual harness PNGs in footer-only and full modes.
A missing layout, clipped text, overlapping command or inactive Queue target fails the case.

The published product scenario gallery has 47 entries, including 13 ViewerSpace lifecycle/workspace frames. Space sidecars bind each unchanged PNG to its canonical run, producing viewer receipt and original native capture provenance; the client-only capture scope must explicitly exclude operating-system chrome and main menus. Replacing an image requires updating both the Space aggregate and the shared product gallery, never overwriting the former origin archive.

Preferences Apply/OK regression coverage keeps canonical default-shortcut pruning on disk distinct from initialized live shortcut resolution. Completion-recovery fixtures retain their exactly-once result assertions and then dismiss each scenario's own completed result and diagnostics before the next family. Rejected-export fixtures derive an outside path from the selected sandbox boundary because the checkout may itself be inside the marked sandbox. Restart-card assertions wait for the painted Dismiss action, not only the logical expanded state. UIA selection failures retain HRESULT, selected identity, detail text, and model-assignment generation for diagnosis.

F7 admission no-activation evidence uses the canonical process-filtered desktop observer across admission and cleanup. Sampling stays outside measured admission spans; final event draining is mandatory and bounded. Any transient owned foreground, missing guard, failed capture or failed drain fails the witness. Foreign application switches, cursor and input changes are diagnostic counts. Storage/Blake3 inventories, route/sample counts, endpoint identity and timing limits remain independent unchanged assertions. ProductUiTests' injected desktop observations retain foreign-interference and transient-owned-activation counterfactual controls.

Durable-store and Move-breadcrumb tests remove each owned reparse entry with the canonical no-follow cleanup helper and require exact target bytes afterward, before the runner archives the run. Historical failed runs stay retained.

### Compiler-policy failure remediation fixtures

Synthetic clipboard-Move admission witnesses allocate a fresh sequence for each invocation, including repeated and predecessor-cluster runs. The production accepted-sequence history remains intact. The witness must also prove that replaying its just-accepted sequence after completion/dismissal returns ERROR_ALREADY_EXISTS without running the mutation barrier again.

Compare fixtures must remove every successfully created test-owned symlink/junction through SelfTest::RemoveAll before archival. They must verify the target's exact bytes after removal. Common.Tests.Runner owns the bounded-buffer FileContentsEqual primitive; its negative controls reject incorrect, shorter, longer and missing contents. Cleanup never follows a link, and an archival refusal remains a failed run even when native assertions pass.

Find result selection setup uses the public Grid selection requests so its current row belongs to the selected set before real keyboard context-menu input. Editing selection IDs alone is insufficient to establish that keyboard precondition.

Regression fixtures wait for observable completion: the Compare body's first rendered frame, the thumbnail menu's posted size command, and a disclosure card's settled height. No-op scroll measurement starts from the existing warm-perf quiescence witness and still requires zero product repaint for an unchanged viewport. The witness drains and resamples at its final quiet decision. Its five observation trials queue a real paint timer after the observation delay. An independent commit trial queues a timer after the first empty-queue observation. Each trial observes the timer in the queue without dispatching it within the original deadline. Timer creation/wait failures retain their actual diagnostics, and the helper remains responsible for draining and observing the real paint.

The Preferences Keyboard Assign fixture starts with its own default shortcut settings and restores the
inherited shortcut snapshot after closing its dialog. The setup witness records the category, filter, row
count, native pane counts, resize failures, and capture state on failure. The Pack tree fixture verifies
the archive provider and exact mount context before reading the approved payload from that archive.

Find selection helpers use Grid selection requests so the current row belongs to the selected set. VLC publication timing covers the focus command through the matching snapshot; trace and focus-probe time is recorded outside that interval without changing the 900 ms ceiling. Popup cadence separately covers known-byte and unknown-byte paused tasks, preserving its idle render/timer ceilings.

The two-synthetic-root SQLite startup-lifecycle case explicitly selects the existing test-only traversal seed for those roots and restores its environment override at the case boundary. Its 15-second completion limit, exact candidate results, status/output/shutdown checks and query-fallback assertions remain unchanged. It also requires both persisted traversal roots to remain currentness-unproven. This case measures lifecycle, not whole-volume MFT seeding cost; dedicated native NTFS MFT/journal cases retain their default path and are required in Full. Never set the traversal override globally for qualification.

Compiler-remediation fixtures must follow the current typed presentation and action contracts. Ordinary Copy throughput labels remain outside the plot in their task-summary rectangles, including long localized labels; the stall band must not move or overlap them. A destination-qualified disk-full cleanup conflict offers Retry, Skip All and Cancel, with Cancel as both default and Escape action. Retry remains one attempt; Skip All preserves the published destination and the failed source. Deferred-consent checks inspect default and Escape actions rather than the incidental order of the action array. Discovery mutation facts count the 1,024 deleted files, 128 directories and root separately (1,153), retaining exact discovery bytes, first-mutation, queue and callback predicates.

Every Commands junction fixture removes its own link without following it and checks the target's exact contents before ordinary parent cleanup. A failed broad run and archival refusal remain failed even when a later focused run passes. Gallery no-activation failures record the observer failure class, process-owned foreground event and guard counters; inspector splitter failures record the gesture stage, range, bounds and capture/focus identities. Diagnostics do not relax desktop, layout, timing or restoration assertions.

The provider matrix must agree with FileSystem7z's existing dual-separator route/name contract, while retaining preferred slash, case sensitivity and single-child-name rejection checks. Every gallery capture and its final event drain must retain the no-activation predicate and report the last attempted observation, availability and error on failure. Splitter diagnostics distinguish logical and physical pointer coordinates and hit-window identities. The deferred-consent matrix reports the risk and each observed typed fact/action/scope field without changing the expected policy. Local independent-volume qualification requires the declared, marked alternate root and the runner's explicit opt-in; never convert an environment-blocked mandatory case into success.

The connection-override popup fixture may hold accepted bridge writer work through the normal reveal delay; elapsed-time metrics that include this checkpoint declare `candidateCheckpoint=heldForPopup` and cannot support an unperturbed throughput comparison.

The synthetic deferred-consent matrix establishes Move context when it requests source retention. Its per-item controls select Apply-to-all false even when that option is offered, so every item must publish its own prompt; separate scoped-cache controls retain their Apply-to-all coverage. A separate EFS Copy control must withhold and reject that Move-only action, retain the pending prompt after rejection, and accept its published Continue action. The fake-MTP discovery and new-file bridge fixtures bind a unique marked-sandbox profile before loading their backend, retain that environment lease through copy/cancellation and provider teardown, and verify exact restoration; they must not replay the caller's journal. The bridge's changed-PUID control requires a second prompt generation and preserves the newer occupant, source and exact identified temporary-object contents. Its recovery metrics observe branches; the separate Compare MTP journal controls establish the journal-file quarantine contract.

Viewer child-process waits must service the parent's bounded message queue so an owned warning stays responsive while the child runs. The existing contained-timeout fixture also uses a hidden message-only timer to prove queue servicing without acquiring focus or changing its 100 ms child timeout. Artifact rotation must unlink disposable prior links without following them, remove read-only disposable entries, and preserve the current last run when cleanup or rename fails. A guarded fixture entrypoint rejects unmarked/drive/active roots; native controls retain exact outside-target bytes and a locked-file failure canary. A regression's expected failing receipt does not qualify the implementation.

The ViewerPE fresh-child parent captures the saved foreground and keyboard-focus
window identities independently, including each HWND, PID and thread ID. A focused
child may legitimately belong to another process or input thread beneath the
saved foreground root. After owned children are quiet, an exact stable foreground
and GUI-focus observation may satisfy restoration without desktop writes; it
requires live unchanged identities, root membership and available GUI information.
It does not relax the write path's focus-owner restrictions: the focused window
must still share the saved foreground window's process and thread. The write path
also requires unchanged input and permitted foreground ownership, rechecks
ownership immediately before writing, and never attaches foreign input queues
or focuses foreign controls.
TestViewerHarnessDesktopObservationDoesNotGrantRestoration is noninteractive:
its independent identity, root, unavailable-GUI and unrelated-desktop
counterfactuals must preserve cross-process/thread write refusal.
RedMonitor viewer/model/file/ETW tests and viewer latency fixtures belong to its standalone project. Consumer validation owns the offline pinned-client controls, actual app producer probes, installed-helper absence/discovery, Preferences compatibility and app-only packaging. No consumer test plan builds, stages or launches a bundled viewer.

FileOps popup telemetry/cadence and synthetic auto-collapse assertions fail their case without
automatically retaining scratch or preventing later families. Cleanup still reaches the owned
worker quiet point and restores settings on every return. A failed quiet point, exact source or
destination byte check, or restored-settings save retains evidence and prohibits family reuse.
`FileOps_ReviewRemediationContracts` injects a telemetry-only rejection after the real fixture's
exact-byte checks and cleanup, requires that injection to be reached, then executes the following
owned fixture. This expected negative control must not be confused with a passing metric result.

No-activation FileOps telemetry and auto-collapse fixtures use
`ScopedNonActivatingDesktopObserver` together with the native activation guard. They permit
unrelated ambient desktop activity, while owned foreground transitions, unavailable observation
or a missing guard fail closed. A global before/after foreground equality is not an ownership
oracle when the person continues using the desktop.

Synthetic Local storage-probe overrides and their route caches are test-thread scoped. A debug
probe must never install a process-wide pointer to stack state or save/replace the production
route cache. The native Local route fixture also exercises a second thread with its own hooks
and cache, and verifies that neither thread changes the other's synthetic identities.

The direct-root metadata fixture grants a read-handle oplock only on its own acquired
directory while denying read sharing. It calls the actual provider's directory-open
helper on a joined worker and requires completion before releasing the holder, with
no oplock-break signal and unchanged target inventory. The fixture completes its
owned canceled overlapped request before releasing storage. `OplockAvailable=0`
records unsupported availability; a positive native NTFS `OplockNoBreak=1` result is
required to qualify this behavior.


Selected-root non-name-surrogate directory-reparse controls may inject the observed reparse attribute of an owned ordinary directory, but must retain its real no-follow bound DIRECTORY authority. Require exactly one injected root observation and one selected-root bound-directory classification, then assert descendant file and directory conflict Skip outcomes, copied sibling bytes, unchanged source/blocker inventories, worker quiet and hook disarming. This seam does not create or validate an operating-system cloud reparse tag.

Physical alternate-volume self-test acquisition requires an already initialized,
reparse-free exact X:\RedSalamander.Perf with a valid ownership marker. The
AllowAlternateVolumeTestRoot switch permits its use, never first creation or marker
initialization. Automatic drive discovery must reject unmarked/missing roots without
writing to them. First initialization is a separate exact-path-authorized action.
An explicitly configured unauthorized alternate root fails visibly; it does not
silently choose another drive. This does not change the separate owned-VHDX contract.
## Hosted retirement and archive verification

Hosted managed callback and worker boundaries retain unexpected managed exceptions
and propagate them through the existing owner after retirement. The display wrapper
must retain both the primary action/setup failure and a display-restoration failure;
restoration must never replace the original cause. This changes no foreground or
desktop-admission policy.

A fresh native evidence archive may use its freshly acquired stable inventory without
an additional pre-move content scan, but must still verify the complete destination
inventory before publishing completion. Recovery with a pre-existing intent must
also compare the current source inventory before moving it. The same-volume,
no-overwrite, reparse and owned-disk checks remain mandatory.

BuildConsoleCheck follows the [console fixture lifetime](../Build/Build_ConsoleAndPaths.md#build-console-fixture-lifetime)
contract: existing canonical active Runner borrowing, standalone owned archival, fail-before-create
validation, explicit/shared fixture compatibility and original/fatal error preservation. Its owning
Pester file retains the original assertions and distinguishes boundary mocks from end-to-end/current
canonical-module-copy coverage.
