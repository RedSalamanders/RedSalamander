# I59 libghostty-vt 1.0.2 migration, ABI review, and Terminal improvements

Status: **DONE — Runtime and DxUi question qualification completed on 2026-12-08. Native Full Release, the original speed gate, both portable packages and both rollback rehearsals passed.**
Priority: P1 before the next Terminal runtime promotion.
Owner: Terminal runtime maintainer. Requested reviewer: Eric.
Planned: 2026-11-07 at RedSalamander `7e7c4e8c68f5b02de7592aeb0e52f6607ce2be81`,
branch `ej/review-remediation-20261031`; the checkout was clean before this document.

Integration update, 2026-11-07: renumbered from I58 to I59 because current
`main` already assigns I58 to planning-lifecycle reconciliation. The integration
base is `c60bee829d6a325c2019f664c32bb797f7ad194c`; its changes since the
planned-at commit do not change the reviewed Terminal source, runtime lock,
overlay, or owning Terminal contract. The original review baseline is retained.

Owner direction, 2026-12-05, selects `libghostty-vt 1.0.2` and DxUi
graphical surfaces for every RedSalamander-owned Terminal question. I59 keeps
both commitments in one plan with separate qualification and rollback. It
keeps the original end-to-end speed ceiling for the final candidate. This
revision reviewed RedSalamander `c3d4f3b880a75c06eb977789e363c20d1188c553`.
The owning Terminal spec describes the current implementation until each
checkpoint's product changes are integrated.

## Reading guide

- [1. Outcome and important findings](#1-outcome-and-important-findings)
- [2. Sources, identities, and review limits](#2-sources-identities-and-review-limits)
- [3. Existing architecture and requirements to preserve](#3-existing-architecture-and-requirements-to-preserve)
  - [DxUi graphical questions](#31-dxui-graphical-questions)
- [4. ABI migration review](#4-abi-migration-review)
- [5. What we patch today, why, and the 1.0.2 disposition](#5-what-we-patch-today-why-and-the-102-disposition)
- [6. Ordered implementation work](#6-ordered-implementation-work)
  - [Runtime qualification and Product admission](#p6--admit-and-package-the-102-runtime)
  - [DxUi questions qualification and Product admission](#p8--qualify-and-admit-dxui-questions)
- [7. Unused interface and possible terminal improvements](#7-unused-interface-and-possible-terminal-improvements)
  - [Released changes and adoption order](#73-released-changes-and-adoption-order)
- [8. Validation and acceptance matrix](#8-validation-and-acceptance-matrix)
  - [Detailed speed review and Windows measurements](#84-detailed-speed-review-and-windows-measurements)
- [9. Risks, stop conditions, and rollback](#9-risks-stop-conditions-and-rollback)
- [10. Recorded and remaining decisions](#10-recorded-and-remaining-decisions)
- [11. Completion checklist and review evidence](#11-completion-checklist-and-review-evidence)
- [Appendix A: every target function](#appendix-a-complete-target-function-inventory)
- [Appendix B: every incumbent loader requirement](#appendix-b-every-incumbent-loader-requirement)
- [Appendix C: all function declaration changes](#appendix-c-complete-function-declaration-changes)
- [Appendix D: all enum changes](#appendix-d-complete-enum-change-review)
- [Appendix E: all public typedefs and callbacks](#appendix-e-complete-public-typedef-and-aggregate-review)
- [Appendix F: public macro changes](#appendix-f-public-macro-changes)
- [Appendix G: complete header coverage](#appendix-g-complete-header-coverage)
- [Appendix H: option/data selector adoption](#appendix-h-option-and-data-selector-adoption)

## 1. Outcome and important findings

Migrate the embedded and floating Terminal plugin from the pre-stable
libghostty-vt source in **Ghostty application 1.4.0** to the independently
released **libghostty-vt 1.0.2**, tag `vt-1.0.2`. Rebuild the private
runtime and its consumers together. Preserve resource bounds, security policy,
performance, plugin ABI, and portable packaging. Qualify and admit that
runtime first. Then migrate RedSalamander's Terminal questions to DxUi
controls and qualify their behavior and performance against the admitted
runtime. Each checkpoint owns its rollback. Section 7 ranks later product
improvements.

| Finding | Evidence and consequence | Required response |
|---|---|---|
| Private option collision | Our overlay assigns placement limits to terminal option **48**. Upstream 1.0 assigns **48** to `RESIZE_WINDOW`; upstream inserted `INVALID=0` and shifted all 48 previous terminal options. | Rederive the overlay. Placement limits **49** and Kitty clipboard-write enable **50** fit the frozen target. Verify the selected assignments in C/Zig against the public ranges in P3. |
| Four currently required symbols disappear | Selection formatting and three encoder setters in our 71-symbol loader no longer exist under their old names. | Replace the encoder exports and rebuild selection copy around the formatter API. A header-only change cannot fix runtime lookup. |
| Data layout changes behind unchanged names | `GhosttyGridRef`, `GhosttySelection`, `GhosttyStyle`, allocator vtables, and several callback payloads change layout. | Recompile every consumer; remove obsolete `.size` initialization only from types that lost it; update renderer and capture canonicalization. Validate native layouts on x64 and ARM64. |
| Kitty pixel getter changes output type | Key 7 returns a `GhosttyString`, key 8 returns the expected byte length, and the batch stops at the first error. | Use typed storage and query metadata before optional pixels. Verify the number of outputs written, distinguish pending from failure, and retain the prior ready image during a replacement. |
| Existing update observation reports the application version | Candidate/status tooling reads `.version` from `build.zig.zon`, rather than the independent library release. | Carry explicit library release identity through the lock, descriptors, status, runtime identity, and workflows. Do not compare app 1.4 with library 1.0 as one version sequence. |
| Required features need runtime admission | Feature-disabled 1.x builds preserve exports and can return `GHOSTTY_UNSUPPORTED`. | Check required build features and optional capability outcomes. Bind the plugin to its exact private runtime pair. |
| Application questions need DxUi controls | Current unsafe paste, clipboard-write, and hyperlink confirmations share a custom Direct2D overlay and Terminal key handling. | Give each RedSalamander-owned question a graphical DxUi surface with actual controls, scoped focus, and one result. Preserve ConPTY input and output semantics. |
| Patch releases change observable VT behavior | 1.0.1 and 1.0.2 fix reflow, rendering recovery, image replacement, grapheme width and line edits under margins. | Add focused witnesses and review intended deltas before freezing the acceptance corpus. Use the paired Windows measurements in section 8.4. |

These are **confirmed static migration incompatibilities**, not claims that the
currently pinned product is broken: its public terminal range ends at 47, so
its current private allocation is valid for its current source.
ABI/source adaptation is L effort (multiple days including native validation),
HIGH fix risk because typed `void*` getters can corrupt memory when their output
storage is wrong, and HIGH confidence at the header/source level. The build
patch's removability and performance outcomes remain unverified.

The findings above have the following source anchors and fix estimates. They
describe future migration work, not reproduced defects in the current product.

| ID / priority | Exact evidence | Effort / fix risk / confidence |
|---|---|---|
| M1 / P0 admission prerequisite | `Tools/TerminalEngine/Patches/Ghostty-WindowsPrivateRuntime.patch:68`; target `include/ghostty/vt/terminal.h:2653` assigns `RESIZE_WINDOW=48` | M / HIGH: wrong generic option interprets a different input type / HIGH static confidence |
| M2 / P0 load prerequisite | `Plugins/Terminal/TerminalRuntimeLoader.cpp:443-523`; all four removed required names are mapped in Appendix B and the target headers | M / MED: load table, formatter ownership, event handling / HIGH static confidence |
| M3 / P0 native ABI prerequisite | Target `include/ghostty/vt/grid_ref.h:109`, `style.h` and selection/callback definitions; current renderer fields at `Plugins/Terminal/TerminalVt.cpp:2037` | L / HIGH: unchanged type names with changed storage / HIGH static confidence, native layout unverified |
| M4 / P0 image correctness prerequisite | `Plugins/Terminal/TerminalVt.cpp:1402-1425`; target `include/ghostty/vt/kitty_graphics.h:355` changes key-7 output to `GhosttyString` | M / HIGH: old getter output storage is too small / HIGH static confidence |
| M5 / P1 release identity | `Tools/TerminalEngine/GhosttyCandidateReview.psm1:412-414` and `GhosttyRuntimeStatus.psm1:258-262`; current lock schema has no distinct library release identity | M/L / MED: schema, receipt and cache compatibility / HIGH static confidence |
| M6 / P1 capability admission | `TerminalRuntimeLoader.cpp` required-symbol and build-info checks, and target `include/ghostty/vt/build_info.h` feature selectors | M / MED: required feature checks and rollback / HIGH static confidence |
| M7 / P1 advisory provenance | `External/TerminalEngine/GhosttyAdvisoryDispositions.v1.json` misidentifies the commit reached by OSV's `fixed` mapping | S / LOW: source-bound explanation only / HIGH static confidence |
| M8 / P7 DxUi question surface | `TerminalSecurity.cpp` confirmation admission, resolution and custom drawing, and `Terminal.cpp` input routing | M/L / HIGH: focus, keyboard, clipboard, and lifetime boundaries / HIGH static confidence |

The build review found a concrete release-input gap. The current lifecycle
expects a Git checkout with exactly two Windows fuzz-path deletions and
materializes separately locked dependency archives. The signed 1.0.2 source
tarball contains neither the Git metadata nor the two files. P1/P2 therefore
require a distinct archive verification and offline bundle materialization
path with package-level checks. [Current lifecycle](../../../Tools/TerminalEngine/GhosttyRuntimeLifecycle.psm1)

Fix estimates overlap; they must not be added as an elapsed-time commitment.

## 2. Sources, identities, and review limits

### 2.1 Exact current and target inputs

| Item | Current product | Reviewed target |
|---|---|---|
| Product being versioned | Ghostty application source containing libghostty-vt | Independent libghostty-vt release |
| Version/tag | Application `v1.4.0` | Library `1.0.2`, tag `vt-1.0.2`, released 2026-11-24 |
| Version sources | Application lock and source version | Release tarball `LIB_VERSION=1.0.2`, Git build fallback `1.0.2-dev`, app `build.zig.zon` version `1.4.1-dev` |
| Commit | `83fb95624b0439ee660c2679b43b38c8b63769cd` | `573c4a21e02311ae87844af26b6a7a179f82858e` |
| Tree | `4dbd485a3b72c6ced65ad7ea447644a5967e382e` | `debe1ec1d0651d73f26a76722b7ed6fd94f033f8` |
| Annotated release tag object | Existing application release | `4e09d42384dfb538e2700ac31d9ba8568dfc7bc5` |
| Zig | Locked 0.17.0, native archive per build-host architecture | `minimum_zig_version` remains 0.17.0; keep exact existing archives unless a separately justified issue requires a change |
| Native public functions | 205 declarations; locked DLL exports also include two CRT helpers, for 207 total | 209 names in upstream's committed native symbol baseline; actual Windows exports still require inspection |
| Public headers | 35 existing headers examined | 36 headers, including new `version.h` |

Current raw lock SHA-256:
`dfd2d6bdf1b9006615b25e9ee75a50320da521ed2c252653d5febbd489b8b147`.
Current normalized overlay SHA-256:
`995cc2b9d39907dfb4b6dac179e844b3f7a7c4279a81df502a693ff7834c8a1d`.

The proposed source is the [official 1.0.2 source tarball](https://release.files.ghostty.org/libghostty-vt/1.0.2/libghostty-vt-1.0.2.tar.gz),
with its matching [dependencies tarball](https://release.files.ghostty.org/libghostty-vt/1.0.2/libghostty-vt-1.0.2-deps.tar.gz).
Published [SHA256SUMS](https://release.files.ghostty.org/libghostty-vt/1.0.2/SHA256SUMS):

| Artifact | Published SHA-256 | This review |
|---|---|---|
| `libghostty-vt-1.0.2.tar.gz` | `1dcafa8a3357f3a6bbf4f2696e61de611400c5469518716793dfffd35f008b3e` | All 4,549,025 bytes matched this hash. Inspected `LIB_VERSION`, the version header and the third-party manifest in memory. |
| `libghostty-vt-1.0.2-deps.tar.gz` | `c56156dbea82fdf71f13bf0d704cdf4393b6a04208d7f9691e0d7f60c7f9ca4d` | All 5,865,305 bytes matched this hash. The archive gate verified the member inventory and five-package closure. |

GitHub reported the annotated tag and commit signatures as valid. Local
Minisign checks for the source, dependencies, and signed checksum list passed.
Independent repeat downloads matched all three signed files. The release manifest also
lists x86-64 and AArch64 Windows GNU archives. These provide upstream
reference builds. RedSalamander admission uses the source-built Windows MSVC
targets, private overlay, and exact product pairing. [Upstream Windows packaging](https://github.com/ghostty-org/ghostty/blob/vt-1.0.2/dist/libghostty-vt/README-windows.md)

### 2.2 Primary upstream references

- [Release announcement, November 6](https://mitchellh.com/writing/libghostty-1-0): independent stable library release.
- [Immutable release source](https://github.com/ghostty-org/ghostty/tree/573c4a21e02311ae87844af26b6a7a179f82858e).
- [Version-matched packaging contract](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/PACKAGING-LIBGHOSTTY.md).
- [1.0.2 API reference](https://lib.ghostty.org/vt/1.0.2/) and its [stability contract](https://lib.ghostty.org/vt/1.0.2/stability.html).
- [Native public symbol baseline](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/src/terminal/c/abi/symbols.txt)
  and [ABI checker](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/src/terminal/c/abi/check.zig).

- [Upstream release notes, including 1.0.1 and 1.0.2](https://lib.ghostty.org/vt/release-notes.html).
- [Exact base-to-target comparison](https://github.com/ghostty-org/ghostty/compare/83fb95624b0439ee660c2679b43b38c8b63769cd...573c4a21e02311ae87844af26b6a7a179f82858e).

On 2026-12-05, the latest stable VT tag was `vt-1.0.2`. The upstream
development branch advertised `1.0.3-dev`. The exact release commit is 463
commits ahead of the installed source with no divergence. A local Git tree
comparison found 482 changed files across the whole upstream repository.
Derive the complete VT header, source, overlay and build closure from the
verified Git objects at P1. The compare API's file list is capped at 300.

### 2.3 What this review establishes

The November review compared the Ghostty application 1.4.0 pin with
`vt-1.0.0`. The December refresh compared all three stable tags with the
current pin and rechecked the current loader at `c3d4f3b88`. The stable tags
have the same 209 native symbols. Headers at 1.0.0 and 1.0.2 have the same
214 public function declarations, including five Wasm-only helpers.
Their changes are mouse and Unicode behavior documentation plus version
macros. The native ABI baselines and the private collision analysis carry
forward. The current loader still requires 71 exports, of which four are
absent from 1.0.2 and 16 surviving declarations differ in text from the
incumbent. The complete base-to-target declaration counts are 10 additions,
six removals, and 30 changes. The appendices retain the original inventory
and link to the current exact target.

This establishes the release identity and static migration surface. Native
Windows ABI layouts and calls, built PE exports and imports, candidate
signatures, product behavior, package integrity and paired timing remain
implementation evidence gates. Section 8.4 identifies the existing
measurements and the work each new comparison must prove.

### 2.4 Drift and other plan owners

Before execution, record dirty and untracked work, re-open the cited sources,
and compare the actual affected path history:

```powershell
git status --short --untracked-files=all
git diff c3d4f3b880a75c06eb977789e363c20d1188c553 -- External/TerminalEngine Plugins/Terminal Common/PlugInterfaces/Terminal.h Tools/TerminalEngine Tools/Build-GhosttyTerminalRuntime.ps1 Tools/Get-GhosttyTerminalRuntimeStatus.ps1 Tools/New-GhosttyTerminalRuntimeCandidateReview.ps1 Tools/New-GhosttyTerminalRuntimeCandidateOverlayReview.ps1 Specs/Terminal RuntimeDependencies.props Directory.Build.targets .github/workflows
git log --oneline c3d4f3b880a75c06eb977789e363c20d1188c553..HEAD -- External/TerminalEngine Plugins/Terminal Tools/TerminalEngine Specs/Terminal
```

The public `ITerminal` boundary is declared in
`Common/PlugInterfaces/Terminal.h`; do not infer a new ABI from this migration.
Recompute lock and overlay hashes.
If the pin or source changes, refresh the inventory before reusing conclusions.

Coordinate with [I51](../WIP/Terminal_Ghostty140_Integration_2026-10-28.md), which retains
its 1.4 qualification residuals, and [I15](../WIP/Terminal_GhosttyUpgradeReviewRemediation_2026-08-28.md),
which retains older paired-evidence remediation. Do not close either using this
proposal. [I56](../WIP/CI_HostedAcceptance_2026-10-31.md) owns shared hosted acceptance;
this plan owns the new library's source-bound native acceptance. Historical
permissions for timed desktop work are not fresh permission for a future run.

The incumbent-to-target ancestry is linear. The target is also reachable
from the upstream development branch in the December review. Keep the
candidate ancestry check for this upgrade. A later genuinely divergent
stable release needs a separately reviewed provenance decision backed by
its signed tag, tree, and specific history.

The active I59 runtime qualification and the question-host prototype use the
[branch's DxUi API 4 pin](../../../Dependencies/DxUi.lock.json).
Main adopted DxUi API 6 in change 512 at source `bc0fe4b0a`.
Confirm the actual pin and host lifecycle when beginning the questions
checkpoint. [H5 on main](https://github.com/RedSalamanders/RedSalamander/blob/bc0fe4b0a47a49b3d7c3fa0e40fc7f1593689cb3/Specs/Plans/WIP/DxUiApi6Adoption_2026-11-25.md) · [API 6 adoption](https://github.com/RedSalamanders/RedSalamander/pull/512)

## 3. Existing architecture and requirements to preserve

The public boundary is RedSalamander's `ITerminal` plugin interface.
`Terminal.dll` owns the child HWND, ConPTY session, input handling, Direct2D/
DirectWrite renderer, UI Automation snapshot, and all Ghostty objects. Ghostty
types remain private to the plugin; do not expose them in host headers/settings.
The plugin privately loads `Plugins/TerminalRuntime/ghostty-vt.dll` after exact
PE machine, size, and raw hash checks. The generated pairing header, runtime
identity, DLL, and notices travel together.

Owning contracts and entrypoints:

- [Embedded Terminal](../../Terminal/Terminal_EmbeddedPlugin.md), especially
  dependency identity, upgrade admission, clipboard, placement, and VT corpus rules.
- [Engine decision](../../Terminal/TerminalEngineDecision.md): private runtime
  choice and maintenance constraints.
- [Runtime lock](../../../External/TerminalEngine/GhosttyRuntimeLock.v1.json),
  [loader](../../../Plugins/Terminal/TerminalRuntimeLoader.cpp), and
  [loader declarations](../../../Plugins/Terminal/TerminalRuntimeLoader.h).
- [Runtime tooling](../../../Tools/TerminalEngine/README.md),
  [tooling governance](../../Testing/Testing_ToolingGovernance.md),
  [validation evidence](../../Testing/Testing_RunEvidence.md),
  [selftests](../../Testing/Testing_SelfTests.md),
  [portable ZIP](../../Installer/Installer_PortableZip.md), and
  [unified CI](../../Build/Build_UnifiedCI.md).

Preserve these invariants throughout the upgrade:

1. No system-library search, downloaded prebuilt DLL substitution, public
   Ghostty plugin, or independent runtime update. Stable upstream ABI does not
   waive our private extensions or exact binary pairing.
2. No synchronous ConPTY write or unbounded formatting/parse/decode on the UI
   thread. Preserve the terminal mutex, reader/worker ownership, generation
   checks, bounded queues, and nonblocking UI close.
3. Stop producers, cancel/join owned work, drain typed posted payloads, release
   all Ghostty handles and callback users, then unload. Borrowed pointers must
   not outlive the protected engine state.
4. Clipboard reads remain disabled. OSC 52/1337 write policy remains
   deny/ask/allow with one synchronous engine reply and asynchronous user work.
   Kitty OSC 5522 writes remain rejected before buffering. The decoded write
   cap remains 256 KiB.
5. Kitty external file, temp-file, and shared-memory media stay disabled.
   Preserve image/APC/pixel bounds, 4,096 retained placements, and 1 MiB of exact
   placement-map allocation; display limits alone do not bound engine retention.
6. Existing copy/selection, search, mouse, key/IME, hyperlink confirmation,
   scrollbar, shell/path authentication, pane routing, live tabs, accessibility,
   and theme behavior remain acceptance requirements.
7. Keep baseline CPU policy and SIMD disabled for this migration. Evaluating
   SIMD, feature pruning, a GNU/MSVC target switch, or debug-symbol shipment is
   a separately measured decision, not an automatic consequence of packaging docs.

### 3.1 DxUi graphical questions

Every RedSalamander-owned Terminal question uses native graphical DxUi
controls. This covers confirmation, consent, retry or recovery choices,
pickers, and any answer field the application introduces. The initial
inventory is unsafe paste, clipboard writes under the `ask` policy, and
OSC 8 hyperlink activation under `ask`. The current implementation
draws these in a custom overlay. Any future Terminal feature in section 7
that asks a question uses this same interaction policy.
[Current confirmation implementation](../../../Plugins/Terminal/TerminalSecurity.cpp)

| Application question | Admission and result |
|---|---|
| Unsafe paste | Hold one bounded pending paste. Deliver the encoded paste only on explicit approval. Preserve bracketed-paste mode and scrub the pending bytes on every resolution. |
| OSC 52/1337 clipboard write | Reuse the async UI-thread consent route after the engine's single bounded synchronous reply. Approval publishes to the standard clipboard on the UI thread. Denial, stale requests and close discard and scrub the payload. Kitty writes and clipboard reads keep their existing engine controls. |
| OSC 8 hyperlink | Show the validated destination through a localized graphical confirmation. Resolve the same pending URI once, through the existing Windows launch route. |
| Any new chooser, question or text response | Use an appropriate graphical DxUi control and a typed response belonging to the active session or command. Apply it only to the admitted request and provide keyboard and UI Automation access. |

Prototype a session-owned child HWND with a real `DxUi::WindowHost` on
the pinned API 4 revision in P7. The existing Terminal HWND clips its child
windows and owns its Direct2D render target and terminal text UIA provider.
The question child owns its own rendering, control tree and UIA entry point.
Forward the child window's messages, including registered focus/accessibility
messages and teardown, through the DxUi host. Prove the child host's clipping,
DPI, focus, and accessibility behavior in both embedded and floating modes
before settling the design. Keep the interaction modeless and session-scoped.
[DxUi hosting guide](../../../docs/DxUi.md#lifetime-and-rendering) · [Terminal host](../../../Plugins/Terminal/Terminal.cpp)

Derive the prompt palette from the existing Terminal theme inputs and the
pinned DxUi defaults. The host already supplies its accent through
`TerminalTheme::hyperlinkArgb`. Verify light, dark, high contrast, DPI and
reduced motion. If a necessary theme input is missing, review a
size-gated theme record extension against both callers and the current
`SetTheme` full-record check. Keep the existing `ITerminal` UUID and vtable
and its release-lockstep contract. [Theme inputs](../../../RedSalamander/TerminalHostSupport.cpp) · [Terminal ABI](../../../Common/PlugInterfaces/Terminal.h)

Use the [DxUi visual and interaction contract](../../UI/UI_DxUiWinUIDesign.md).
Keep one nonblocking interaction owner per Terminal session. Bind admission,
rendering and completion to the owning pane or floating window and current
session/request generation. Present and resolve questions without holding the Ghostty/session lock.
Perform any authorized clipboard action on the UI thread after resolution.
Use localized strings and real DxUi action controls with accessible names
and focus navigation. Honor the host
theme, high contrast, DPI, reduced motion and keyboard routing.

Present application questions and collect their answers outside the Ghostty
grid, ConPTY stream, scrollback, and terminal copy/Find text. Consume their
keyboard and pointer input in the graphical surface. Preserve the existing
Enter/Cancel/Escape behavior for the three migrated confirmations and route
focus back to the still-live original owner after resolution when that
surface still owns focus. Shell or TUI questions emitted by the child process
continue through ordinary terminal I/O and render as terminal content.

Both host pretranslators recognize descendant HWNDs, and the Terminal
shortcut route currently blocks configured commands while a confirmation is
visible. Assign key ownership using the actual live question HWND and
session/request generation. The shortcut request carries instance/generation
and key data. Use the actual target at the host routing boundary or verify
focus on the owning UI thread. Deliver Tab, arrows, Space, Enter and Escape
to the focused DxUi control when it owns those keys, including configured
shortcuts that would otherwise be blocked. Suppress conflicting Terminal
commands and duplicate character/key-up routing. Keep shell text UIA
available through Terminal and expose question actions through the DxUi
provider without duplicate focus announcements.
[Embedded routing](../../../RedSalamander/FolderWindow.Interaction.cpp) · [Floating routing](../../../RedSalamander/FloatingTerminalWindow.cpp) · [Shortcut request and handling](../../../Common/PlugInterfaces/Terminal.h)

The questions checkpoint migrates the three confirmations in the table.
Current Find, history Suggestions, and the dismissible font notice are
separate existing command and information surfaces. Review a redesign of
those surfaces independently. Any future application-owned question follows
this section.

Qualify both embedded and floating hosts. Drive genuine DxUi controls with
pointer and keyboard routes and verify UIA focus, names, Invoke and
dismissal. Capture PTY I/O and terminal text with synthetic fixtures so a
graphical question and its response leave the expected byte stream intact.
Interleave two sessions, output under a prompt, stale payloads, denial,
repeated input, screen transitions and owner close. Verify single completion,
payload retirement, restored focus when still owned, and separate child-shell
input. Hidden sessions stay focus-neutral. Section 8.4 measures question
latency, bounded pending work and settled redraw independently of VT speed.

At P8, put the enduring question behavior in the
[Terminal contract](../../Terminal/Terminal_EmbeddedPlugin.md) and update
the [Terminal user guide](../../../docs/Terminal.md) with the qualified
interaction. The existing public `ITerminal` interface owns the host/plugin
boundary throughout.

## 4. ABI migration review

### 4.1 Compatibility boundary and complete inventory

1.0 stability applies to upstream's 1.x public ABI. It does not make our older
pre-stable headers compatible with 1.0, nor stabilize our private enum additions.
Windows also has no ELF SONAME check to protect this consumer. Keep exact-pair
loading and add a descriptive library-version/feature check.

The comparison found **10 added, 6 removed, and 30 changed textual function
declarations**. Three changes only rename an output parameter. The other changes
require signature or source-contract review. Of the 71 functions our loader
requires, **4 are removed** and **16 have changed declaration text** (one of the
16 is only an output-parameter rename). Appendices distinguish those cases.

The target has 209 native public symbols and five additional Wasm-only helper
declarations. Do not compare 214 header declarations with a Windows DLL and call
the five Wasm omissions failures. Conversely, the old two CRT export helpers
are not public terminal capabilities. Recompute actual export count and digest
after the candidate build; neither 207 nor 209 alone is the new DLL allowlist.

### 4.2 Required symbol and signature adaptations

| Area | Current usage | 1.0 change and implementation work |
|---|---|---|
| Keyboard setup | `ghostty_key_encoder_setopt_from_terminal` | Resolve `ghostty_key_encoder_set_from_terminal`; retain terminal-mode refresh before encoding. The unused generic `setopt` also becomes `set` if later used. |
| Mouse setup | `ghostty_mouse_encoder_setopt`, `ghostty_mouse_encoder_setopt_from_terminal` | Resolve `ghostty_mouse_encoder_set` and `_set_from_terminal`; use new enum values and check results. |
| Selection copy | `ghostty_terminal_selection_format_buf` with `GhosttyTerminalSelectionFormatOptions` | Both selection-format functions/options disappear. Configure `ghostty_formatter_set` with plain output, unwrap/trim, selection, and explicit extras; use buffer formatting. Reset selection options afterward or use a separate owned formatter so Find never inherits a copy selection. Keep two-pass required-size handling and byte caps. |
| Formatter creation | Constructor takes options by value | New constructor takes allocator, output handle, and terminal only; apply every required option with checked setters. Add setter-failure rollback stages and destructor coverage. Preserve current Find snapshot trimming and wrapping. |
| Key and mouse byte output; paste encoding | Caller-owned `char` buffers | Encoders now accept `uint8_t*`. Update buffer storage/spans at all call sites, including tests and overflow retries, without introducing extra copies or changing UTF-8 ownership. |
| Event setters | Most return `void` | Setters now return `GhosttyResult`; validate each result before encoding. Do not send partially updated reusable events after failure. |
| Key text | `set_utf8(event, const char*, length)` | Now accepts `GhosttyString`; getter also returns `GhosttyString`. Keep backing bytes alive through encoding and test empty/non-ASCII text. |
| Viewport scroll | Returns `void` | Returns `GhosttyResult`; handle failure in wheel, scrollbar, Enter-follow, and test code. Scroll tags are renamed. |
| Other public functions | Not currently resolved | Focus/color-scheme/mode/size-report encoders, OSC result handling, `select_output`, and SGR attribute access also change. Record them in the inventory so future adoption uses 1.0 declarations. |

`TerminalRuntimeLoader.h/.cpp` must change together: `decltype` declarations,
all required lookups, new entries, failed-load cleanup, `Unload()` nulling, and
the source-contract expected symbol set. A build succeeding against new headers
does not prove that runtime string lookup resolves the same names.

### 4.3 Layout and initialization changes

| Type/family | Verified source change | Consumer obligation |
|---|---|---|
| `GhosttyGridRef` | Removes leading `size` | Remove obsolete assignments; check tracking/selection, hyperlink lookup, snapshots, and copied references under resize/pruning. |
| `GhosttySelection` | Removes leading `size`; embeds the changed grid refs | Update character/rectangle/word/all selection, format configuration, anchor lifetimes, and teardown. Never reuse old byte layouts. |
| `GhosttyStyleColor` | Tag becomes `uint8_t` instead of enum-sized storage | Check union/tag decoding and native offsets. |
| `GhosttyStyleColorValue` | Removes the old `uint64_t _padding` union member | Do not assume the old union size/alignment survives; verify the containing color/style layouts. |
| `GhosttyStyle` | Removes `size` and boolean fields; adds `GhosttyStyleFlags` plus reserved storage | Replace every bold/italic/faint/blink/inverse/invisible/strike/overline read with the named flags and use `GHOSTTY_STYLE_UNDERLINE`. Update render and test snapshot logic together, preserving semantic hashes. |
| Cursor/layer types | Unifies into `GhosttyCursorStyle` and `GhosttyImageLayer` | Replace removed type/enumerator names. Keep layer ordering and background/text/image composition unchanged. |
| Notification/progress/program-status/semantic-prompt payloads | Remove leading `size` | No callbacks are currently registered for these options. Any later adopter must use new payload layouts and copy borrowed strings before returning. |
| `GhosttyAllocatorVtable` | Four named callback typedefs and four reserved pointers | Zero reserved storage if a custom allocator is introduced; test WIC callback allocations against the engine allocator. Current default allocation is not permission to change allocator policy. |
| Formatter options/extras structs | Removed; replaced with enum-keyed options and a `uint32_t` extras mask | Avoid compatibility copies of deleted types. Explicitly set output format, wrapping, trim, selection, and extras. |
| Sized types that remain | New helper `GHOSTTY_INIT_SIZED`; native runtime helper also available | Use the macro for actual sized types; it adds no runtime dependency in C++. Do not apply it to types whose `size` field was removed. |

Appendices enumerate every changed aggregate and every enum/macro delta, including
unused interface. Verify `sizeof`, `alignof`, `offsetof`, enum width/signedness,
callback conventions, pointer/`size_t` widths, and flag masks using MSVC and the
candidate runtime on **both** native architectures. Upstream's committed type
goldens cover Linux x64, macOS ARM64, and Wasm, not our two Windows layouts.
Use its `ghostty_type_json()` diagnostic manifest as input where applicable;
do not copy a Linux layout or claim cross-compilation proves native execution.

### 4.4 Typed generic getters, enums, and callbacks

Function-pointer types alone cannot validate enum-keyed `void*` output storage.
Review every used option/data key with its candidate documentation and Zig
`InType`/`OutType`, including each element of all `*_get_multi` arrays.

- Terminal options move from 0–47 to 1–48; `INVALID=0` is new. Encoder,
  system, search, selection-gesture, OSC, and snapshot option/data enums also
  gain invalid sentinels or other naming/value changes. Never preserve numeric
  casts or hard-coded enum aliases through the migration.
- `GHOSTTY_RENDER_STATE_OPTION_*` becomes `..._OPT_*`; row options follow the
  same convention. Cursor and scroll constants change names. Named modes are
  renamed for readability; their encoded values must be checked against the
  appendix rather than inferred from names.
- Kitty image `...DATA_PIXELS` returns a **`GhosttyString`**, and
  `...DATA_EXPECTED_LEN` returns a **`size_t`**. Query required metadata and
  expected length before optional pixels. A multi-get returns the first error
  and `out_written` is the count of initialized outputs. Consume only that prefix.
  `GHOSTTY_NO_VALUE` on pixels means pending. Replace the old compression
  selector and pointer/length pair with the decoded pixel contract. Check
  format, dimensions, checked byte arithmetic, storage limits and
  `pixels.len` before copying owned bytes under the engine lock. Preserve the
  last ready image during a chunked replacement and retire it on a completed
  replacement or an actual removal. [Pixel and batch contracts](https://github.com/ghostty-org/ghostty/blob/vt-1.0.2/include/ghostty/vt/kitty_graphics.h#L322-L373)
- Clipboard, PTY, PNG, and other existing named callback function typedefs have
  unchanged declaration shapes in this comparison. That does not preserve the
  layout of their pointees, allocator vtables, callback lifetime, or reentrancy
  rules. Preserve synchronous clipboard replies and shared PNG callback-user
  ownership through the last runtime instance.
- Treat `GHOSTTY_UNSUPPORTED` separately from `NO_VALUE`, buffer growth, and
  actual failure. Missing required renderer/input/formatter/selection/grid/Kitty
  capability must fail initialization; optional feature UI must not appear usable
  when its implementation is compiled out.

### 4.5 Version and capability admission

Recommended runtime admission is still exact raw hash + PE + size pairing,
followed by resolving the required 1.0 symbols, checking `ghostty_version()` and
the numeric build-info version, and checking required feature flags. Check for
the reviewed 1.0.2 identity, including release/pre-release status, rather than
accepting an arbitrary 1.x DLL. Future 1.x upgrades still use this review process.

Make library release identity explicit in machine contracts. The recommended
shape is a typed library-release identity (`product=libghostty-vt`,
`version=1.0.2`, `tag=vt-1.0.2`) alongside the existing repository commit/tree
and source-version metadata. Do not silently reinterpret an application's
`upstream.version` field. Version any incompatible lock/identity/descriptor
schema change, retain explicit historical readers as needed, and reject old
evidence as admission for new inputs. Section 6 assigns the full consumer work.

## 5. What we patch today, why, and the 1.0.2 disposition

The [incumbent Windows/private-runtime patch](../../../Tools/TerminalEngine/Patches/Ghostty-WindowsPrivateRuntime.patch)
has five concerns across seven upstream files. The [1.0.2 overlay](../../../Tools/TerminalEngine/Patches/Ghostty-Vt102-WindowsPrivateRuntime.patch)
rebases those five concerns across eight files. The eighth file registers the
private placement-limits type in the upstream C ABI schema.

### 5.1 Build/link policy — `build.windows.reproducible-link`

**What:** in `src/build/GhosttyLibVt.zig`, the Windows library forces LLVM,
LLD, and stripping at the library root module. The existing MSVC-related UBSan
handling around that insertion is upstream code, not our addition.

**Why:** the private product does not currently ship a Ghostty PDB. This pins
the intended linker/debug-information behavior and keeps the production layout
consistent with our verification and size envelopes. It does **not** guarantee
identical DLL bytes across clean builds; raw hash pairing records each real build.

**1.0.2 disposition** retains the six-line Windows hunk. The supported strip
option controls `vt_c.strip`. The admitted Windows builder also selects
LLVM and LLD at the C library root. The pristine builder's explicit
LLVM/LLD selection is scoped to its ELF branch. The admitted MSVC outputs
have 209 public exports, the existing import-module set, and exact size
envelopes of 2,014,208 bytes on x64 and 1,771,520 bytes on ARM64. Warm
reuse and forced offline rebuilds matched the native raw DLL hashes for
these locked inputs.

**Proof required:** clean and warm cache builds, offline forced rebuilds,
header/runtime identity, actual exports/imports/machine/size, plugin load/unload,
and documented disposition with no claim of bit-for-bit reproducibility.

### 5.2 Kitty clipboard protocol gate — `clipboard.kitty-write-disable`

**What:** `terminal.h` and `src/terminal/c/terminal.zig` add a boolean private
option. `stream_terminal.zig` checks it before buffering a Kitty OSC 5522 write
and responds with `ENOSYS` when disabled. Its runtime default is enabled;
RedSalamander explicitly disables it before admitting any input. OSC 52 and
1337 use the normal host policy and remain supported.

**Why:** Kitty write completion expects a synchronous truthful result. The host
may need asynchronous user consent and clipboard I/O. Some Kitty requests have
metadata indistinguishable from legacy writes at the current callback, so
rejecting them later in the host cannot implement this protocol policy reliably.
The public 256 KiB write cap limits decoded data; it does not replace the gate.

**1.0.2 disposition:** retain the concern unless a public 1.0 mechanism can reject
this exact protocol before buffering while preserving legacy writes and reply
timing. The complete public terminal range has no equivalent boolean
option. Use the private assignment selected in P3, with **50** as the
verified contiguous value.
Keep public read callback null and the decoded-data cap as independent controls.

**Proof required:** disabled transaction never buffers or calls the host; one
correct rejection response; legacy writes still reach the callback; null/reset
semantics; initialization fails if the gate/cap/read-policy setup fails; no
inner consent/retry loop; cancellation/teardown with a queued host prompt.

### 5.3 Exact placement accounting — `kitty.placement-accounting`

**What:** `src/terminal/kitty/graphics_storage.zig` computes the retained
placement hash map's allocated bytes, including header, metadata, keys, values,
alignment, and allocated capacity rather than logical entry size alone.

**Why:** a small number of large-capacity maps can retain more memory than a
`count * sizeof(value)` estimate shows. We need exact engine retention evidence,
not merely the number of placements the renderer chooses to display.

**1.0.2 disposition:** retain or replace with an equivalent upstream accounting
primitive only after checking the target's map representation and Zig 0.17's
allocator/hash-map layout. The source review did not find the private accounting
methods in 1.0. Revalidate the mirrored map-header and capacity calculation;
never carry the formula forward on source resemblance alone.

**Proof required:** allocator-observed allocated bytes match exposed accounting
across growth boundaries and both architectures; empty/retained-capacity states;
rejection leaves allocation unchanged; no overflow in capacity arithmetic.

### 5.4 Admission and memory limits — `kitty.placement-capacity`

**What:** the same storage implementation adds hard defaults of 4,096 entries
and 1 MiB; validates count/allocation admission before mutation; reserves before
garbage collection; preserves explicit replacement and pin ownership; and keeps
configured limits when image storage is disabled/reset. Terminal option handling
validates all initialized screens before applying a limit change to any screen.

**Why:** image-byte limits do not independently bound placement metadata. A
failed allocation/admission must not partially mutate IDs, generations, counts,
map allocation, or tracked pins. The caller retains a rejected placement/pin.

**1.0.2 disposition:** retain this product requirement. Upstream 1.0's placement
implementation has changed, including parent/relative-placement handling; port
the invariant into that implementation rather than replacing its newer logic
with the old patched function. Confirm regular, virtual, relative, and alternate
screen paths cannot bypass the same retention bound.

**Proof required:** below/at/above count and byte limits; exact-ID replacement
at capacity; allocator failure; rejected caller pin; generation/internal-ID
stability; pruned-parent and relative-placement behavior; deletion/reset;
two-screen all-or-nothing limit changes; long-running retention/teardown.

### 5.5 Private observation/control ABI — `kitty.private-placement-abi`

**What:** `terminal.h` adds the sized `GhosttyKittyPlacementLimits` structure
and private terminal option. `kitty_graphics.h` and both C binding Zig files
expose count, allocated bytes, count limit, and byte limit through Kitty data
keys 3–6. C/Zig compile-time guards protect the allocated numbers.

**Why:** the host must lower/verify the limits and record actual engine
retention. Renderer-local counters cannot prove the runtime obeys its bounds.

**1.0.2 disposition.** The verified contiguous assignments are placement
option **49**, clipboard-write option **50**, and Kitty data keys **3–6**.
Terminal options and Kitty data keys have independent ranges. Probe a
higher local private block such as `0x40000000` in both C and Zig using the
frozen 1.0.2 enum and ABI tools. Check the signed C integer representation,
dispatch, native x64/ARM64 readback, and every public value and sentinel.
The range would be a RedSalamander convention. Retain the verified
contiguous assignments if the probe fails or the added complexity lacks
value. Record the selected values in P3 and keep exact-pair admission and
guards against future collisions in either enum space.

**Proof required:** candidate C/Zig equality and uniqueness, old number-48
collision rejection, wrong-size/zero/over-hard-limit requests, valid lower limits,
all four readbacks on both screens, and the actual production capture path.

### 5.6 Things we do in the host but do not patch upstream

- ConPTY, Direct2D/DirectWrite, WIC PNG decoding callback, pixel conversion,
  upload/cache scheduling, and UI Automation are our plugin integration.
- Clipboard consent, unsafe paste, hyperlink confirmation, and authenticated
  shell/path handling are host policy. The overlay does not implement their UI.
- Runtime PE/import/export validation, raw hash pairing, notice staging, native
  Zig selection, leases, and child-process containment live in build/tooling code.
- Current public upstream support for clipboard read/write limits, Kitty image
  limits/media restrictions, hyperlink URI lookup, input encoding, and render
  snapshots is not a reason to describe those APIs as private patches.
- Historical ARM64 test-runner transport adaptations are qualification machinery,
  not shipped runtime changes. Re-evaluate whether they are still required and
  prove removal afterward; do not port obsolete workarounds automatically.

The overlay review must map every old concern to **retain**, **replace with
public equivalent**, or **remove with proof**, and state affected files, reason,
verification, and maintenance owner. Preserve the existing cap of five concerns,
16 upstream files, and 2,500 total changed lines. Exceeding a cap requires a
separate decision; renaming or merging concerns must not hide extra behavior.

## 6. Ordered implementation work

I59 has two separately reviewable and admissible checkpoints. The runtime
checkpoint is P0–P6. The questions checkpoint is P7–P8. The runtime can
qualify, merge and be packaged with the current confirmation surface.
Begin question qualification on that admitted 1.0.2 Product. A hosting
prototype may proceed independently of runtime qualification.

| Checkpoint | Gate and evidence owned here | Rollback |
|---|---|---|
| 1.0.2 runtime | Exact private runtime/Terminal pair, native stack, existing Terminal behavior, Product ZIPs, and original Product → 1.0.2 speed gate | Restore the frozen incumbent deployment tuple from P0. |
| DxUi questions | Embedded and floating question surfaces, same-runtime question comparison, final Product ZIPs, and original Product → final end-to-end speed gate | Restore the admitted 1.0.2 Terminal presentation from P6 with its matching runtime closure. |

Record qualification and rollback evidence at each checkpoint. The two
checkpoints are required for I59 to move to Done. Internal admission and
external publication follow their existing independent controls.

### P0 — Freeze the incumbent and the accepted migration scope

- [x] Recheck section 2 drift; coordinate I51/I15/I56; create an isolated `ej/`
      work branch/worktree when implementation is authorized.
- [x] Freeze current source, lock, overlay, runtime identity, full dependency/
      notice closure, build receipts, DLLs, and a rollback manifest before a build
      can replace any output. Do not terminate independently launched programs.
- [x] Capture the current source-bound, test-enabled Release VT corpus and its
      control hashes **before** adapting host code. Preserve existing failed runs.
- [x] Confirm the actual supported profiles/packaging gates and select already
      initialized, marked `X:\RedSalamander.Perf` roots. Do not initialize a new
      drive-root path or infer authorization from historical E:/C: evidence.
- [x] Freeze the runtime and ABI adaptation scope, with the current
      confirmation surface as a runtime regression control. Freeze original
      Product samples and ceilings, corpus, semantic serialization, and
      expected deltas before measuring. Retain the incumbent Product receipts
      and compatible artifacts for the final end-to-end comparison at P8.
      The optional section-7 work has its own later scope.

Exit: reproducible baseline and rollback packet; scope and evidence identities
recorded. No canonical pin change.

### P1 — Authenticate and model the independent release

- [x] Resolve `vt-1.0.2` tag/object/commit/tree and ancestry; verify release
      signatures using the trusted upstream signing key through the governed
      archive/provenance workflow, including signed checksum and dependency archive.
- [x] Repeat independent source downloads; compare hashes. Preserve both the
      pristine authenticated Git source needed by candidate review and the
      official pruned release tarball; explain their intentional packaging differences.
- [x] Bind explicit independent-library release/version identity through the lock and
      each bound descriptor/status/runtime identity schema and validator. Retain
      the repository commit/tree and source version separately. Decide schema
      revisions and historical readers explicitly; reject mixed old/new evidence.
- [x] Extend source review scope to packaging/version/ABI inputs newly relevant to
      1.0: `LIB_VERSION`, `PACKAGING-LIBGHOSTTY.md`, `deps/libghostty-vt*`,
      `src/build/Config.zig`, `src/terminal/build_options.zig`,
      `src/terminal/c/abi/**`, version/header generation, and their imported build
      dependencies, in addition to the existing governed VT scope. Derive the
      actual closure; do not rely on the truncated compare API file list.
- [x] Bind the verified Git tree, signed source archive and signed dependency
      bundle separately in the descriptor and receipts. Map build-relevant
      paths in the release tree to the reviewed Git blobs. Record the release
      version file, other intentional packaging differences and approved
      omissions. Keep repeat-download and clean-source checks on both routes.
      Preserve the descendant requirement for this exact target and record
      a future divergent release as a separate review if it occurs.
- [x] Update status observation/release preflight to identify stable `vt-*`
      releases separately from application `v*` tags and development branch head.
      Preserve Locked's zero-network mode, exact Candidate no-substitution,
      OSV commit queries, time bounds, and read-only workflow permissions.
- [x] Rebuild the lock-bound advisory disposition against the candidate. The
      existing [disposition](../../../External/TerminalEngine/GhosttyAdvisoryDispositions.v1.json)
      previously labeled OSV's `108cacb17ed8990840cd14abfce43d8ed8503ca1` an application fix.
      [OSV](https://osv.dev/vulnerability/CVE-2024-56803) points to the
      [VT 1.0.1-dev version change](https://github.com/ghostty-org/ghostty/commit/108cacb17ed8990840cd14abfce43d8ed8503ca1).
      The [actual Ghostty application fix](https://github.com/ghostty-org/ghostty/commit/25a4a89ee3d31e35148d7e75064214efe2a057a1)
      predates and is an ancestor of both pins. Record that ancestry and the
      candidate's lib-only reachability, then bind the corrected disposition
      to the new lock digest and source commit. Cover the app-tag versus
      VT-tag collision in the advisory/status tests.
- [x] Cover wrong release product/tag, app/library version confusion, prerelease,
      moved tag, commit mismatch, invalid signature, stale descriptor, source/deps
      mix, missing `LIB_VERSION`, no-network Locked, and oversized/truncated
      metadata. No automatic lock edit, branch, issue, or PR creation.

Files include the `GhosttyRuntime*` and `GhosttyCandidate*` modules, owning
schemas in `Specs/Terminal`, their entrypoints/tests, and the status/native/
product qualification workflows. Include every changed dependency in cache and
workflow identity keys. Read tooling governance before editing `Tools/`.

Exit: authenticated, exact, library-aware candidate review and descriptor.

### P2 — Reconcile build inputs, dependencies, and notices

- [x] Build from the signed library source and matching signed bundle selected
      in P1. Keep the Git tree for ABI/source review and overlay derivation.
      Give the pruned archive its own source-admission path. The current
      lifecycle checks Git status for exactly two tracked Windows fuzz-file
      deletions, and the official release tarball contains neither path.
      Keep that exception scoped to the legacy Git input.
- [x] Validate the signed source archive hash and layout before materializing
      it in a fresh owned root. Reuse guarded archive checks for paths,
      types, required members, case collisions, and reparse/link rejection.
      Verify the extracted files against their approved member manifest
      and the P1 Git-to-release comparisons. The archive lane uses that
      pristine inventory in place of the Git-status and fuzz-file predicate.
      Keep any temporary Git index or patch check confined to the extraction
      so it cannot discover or modify the enclosing Product worktree.
- [x] Check the normalized overlay against the pristine extracted bytes.
      After application, compare the affected files and full extraction
      inventory against the reviewed overlay and P1 manifest. Fail closed
      on unexpected differences, missing members, stale staged bytes, or
      patch drift. Restore a verified pristine extraction after interrupted
      application.
- [x] Consume the official archive's `LIB_VERSION=1.0.2` and verify the
      header macros, runtime string and numeric build info agree. Add negative
      controls for the Git fallback `1.0.2-dev` and app `build.zig.zon` version
      `1.4.1-dev`. Use the upstream Windows GNU ZIPs for reference only. Build
      the private source-based pair for Windows MSVC x64 and ARM64.
- [x] Inspect actual target build options. Existing lock spelling includes
      `-Doptimize=fast`; 1.0 packaging documents `ReleaseFast`, while the exact Zig
      source uses `standardOptimizeOption`. Verify accepted spelling using the
      pinned 0.17.0 toolchain, record it once in the lock, and require the runtime
      to report ReleaseFast. Do not infer accepted flags from documentation alone.
- [x] Retain native aarch64 Zig on ARM64 hosts, x86-64 Zig on x64 hosts, baseline
      CPU, SIMD-disabled policy, explicit feature configuration, clean cache
      isolation, bounded contained subprocesses, repository runtime lease, and
      current non-destructive output ownership rules.
- [x] Reconcile the release's dependency manifest with the **actual** selected
      build graph. It lists Aro, Highway, simdutf, translate_c 2.0.0, uucode 0.2.0,
      and Wuffs; build-only and feature-disabled inputs do not all become shipped
      code. Do not copy the incumbent Aro/Pixels/uucode/translate_c closure or
      its eight notices unchanged.
- [x] Use the signed `-deps.tar.gz` as the release transport. Preserve
      per-package identity, member content hashes, and license paths and
      hashes when staging its Zig package directories for offline
      `--system`. Carry the bundle and constituent identities through the
      candidate lock, cache keys, notices, and build receipts. Verify that
      the selected build graph and notice extraction consume only reviewed
      members, with explicit dispositions for unused packages.
- [x] Test malformed layouts, unexpected and missing members, case/path
      aliases, mismatched source and dependency releases, modified files,
      missing licenses, interrupted extraction/overlay, stale cache
      contents, and an isolated forced offline rebuild. Retain the
      legacy path's existing clean-source and offline controls.
- [x] For every reached package and vendored source, record transport/content
      hashes, license identity, purpose, feature condition, and shipped notices.
      Inspect embedded simdutf even if SIMD stays disabled; prove why an unused
      component is excluded. Remove a legacy notice only after proving no
      shipped code still requires it. Keep a complete, ordered lock closure.
- [x] Verify no new C++ runtime or external DLL import is introduced. Keep import
      policy strict; classify a new import rather than widening its allowlist.
- [x] Update archive layout/root detection, offline materialization, stale cache
      invalidation, runtime outputs/header locations, PE size envelopes, notices,
      and generated identity as required. Keep candidate mode out of Product.
- [x] Finish the build-hunk retain/remove proof from section 5.1. After P3,
      bind the final Windows exports, imports and size envelopes to the exact
      patched candidate. Keep any pristine build observations as diagnostics.

Exit: isolated x64/ARM64 candidate build definitions and complete lawful package
closure; no canonical admission.

### P3 — Rederive and verify the five-concern overlay

- [x] Port each concern using section 5's invariants and the 1.0.2 source.
      Preserve upstream parent/relative-placement and decoder fixes.
- [x] Select the private assignments using the C/Zig probe in section 5.5.
      Record the chosen range and per-enum values, including the verified
      49/50 and 3–6 assignments if the higher block is declined. Update
      guards, source-contract fixtures and the option-48 negative control.
- [x] Exercise engine-level clipboard and placement behavioral controls before
      relying on production host tests. Check exact map bytes against allocation
      observations, not a duplicate of the accounting formula.
- [x] Verify pristine and applied source inventories, the normalized full-index
      patch, the concern ledger, and the schema-valid private ABI assignments.
      For the signed archive route, the reviewed release descriptor binds the
      pristine and patched inventories and the canonical lock binds its digest.
      The legacy Git candidate tooling keeps its separate immutable P4 descriptor.
- [x] Respect the five-concern/file/line caps and fail closed on drift.

Exit: independently reproducible overlay diff and approved concern ledger.

### P4 — Adapt the plugin, loader, and exact Windows ABI

- [x] Update required runtime symbol resolution, member signatures, cleanup,
      diagnostic strings/satellites if needed, version/feature admission, and
      required-symbol source contracts.
- [ ] Complete every change in section 4 and all used entries in the appendices.
      Include `Terminal.cpp`'s test-enabled runtime checks, `TerminalVt.cpp`,
      `TerminalSecurity.cpp`, `TerminalInternal.h/.cpp`, and VT corpus code.
- [ ] Rebuild selection formatting with checked formatter configuration; restore
      state after copy and verify Find/UIA snapshots contain the full intended
      document, not the last selection. Preserve privacy and clearing behavior.
- [x] Convert style field reads/semantic serialization, cursor/layer/scroll/mode
      names, byte buffers, result handling, and Kitty pixel getter output types.
- [x] Query Kitty metadata and expected length before optional pixels, consume
      only the initialized output prefix, and qualify first upload and
      chunked replacement with the real capture/pipeline. Cover pending
      pixels, old visible generation, promotion, cancellation and retention.
- [ ] Review every used data/option key against C docs and Zig types. Exercise
      wrong-type hazards with valid typed probe storage, not deliberate writes
      through undersized buffers.
- [x] Extend rollback injection to new formatter/configuration/admission stages.
      Assert no live handles, callback users, queues, workers, or HWND payloads
      remain after each failure and close/reopen loop.
- [ ] Run a real MSVC-to-Zig C ABI probe on native x64 and ARM64. Compare types
      and call behavior, including callbacks, strings/slices, return values,
      private limits, buffer query/retry, and `*_get_multi` error reporting.
- [x] Do not change `ITerminal` UUID/vtable or settings solely for this upgrade.
      If compatibility cannot be preserved, stop for a separate explicit design.

P4 completes when the new plugin/runtime pair passes native ABI and
focused behavior, including the existing confirmations, clipboard policy
and PTY behavior. P7 implements the new UI.

### P5 — Qualify correctness and performance before admission

- [x] Execute upstream lib-vt C/Zig/example/header tests on native x64 and ARM64
      through the governed runner. Check the actual 1.0.2 test targets and their
      availability before reusing the old three-target workflow. Unsupported upstream ABI
      golden targets remain declared separately from our Windows probe.
- [ ] Run focused Terminal contracts plus the normal-order/predecessor/repeat
      coverage for affected Commands. Preserve readiness, shutdown, timeout,
      identity, desktop-restoration, and no-activation assertions.
- [x] Rebuild test-enabled Release corpora against the correct old/new
      headers in isolated lanes. Compare the original Product with the
      runtime candidate using the existing confirmation surface. Run the
      targeted suite in sections 7.3 and 8.4 and preserve the original
      Product corpus, controls, machine identities and p95 ceiling for P8.
      Exercise and record the existing confirmation flow through the new ABI.
- [x] Collect exactly 200 raw samples each for VT ingest, snapshot, and hosted
      render on the same machine/profile, along with control digests and all
      existing Kitty/process memory counters. Run the authoritative paired
      validator and require candidate p95 at most `ceil(original Product p95 × 1.10)`.
- [x] Preserve the currently normative x64 paired gate. The proposed ARM64
      acceptance in D6 also requires native paired measurements: explicitly
      extend the corpus/receipt contract if its current x64-only route cannot
      capture ARM64, then compare old/new ARM64 on the same ARM64 machine with
      the same 200-sample protocol and 1.10 ceiling. Never compare x64 timings
      with ARM64 or count a cross-built executable as a native measurement.
- [ ] Characterize reviewed semantic changes before freezing the timed corpus.
      Add independent expectations for emoji width with mode 2027, resize and
      prompt redraw, soft wraps and prompt marks with margins, Kitty
      placeholders and chunked replacement, and OSC 72 fallback. Preserve
      the reviewed `dcs-high-byte-preservation` disposition. For any present
      difference in the paired corpus, identify the exact expected-delta step
      and update the owning contract and validator before running an admitting
      pair. The unchanged PTY-output and snapshot control digests must match.
      Record the existing confirmation and PTY controls. P8 owns the new
      question surface. Same-cell mouse deduplication belongs to the
      opt-in follow-up.
- [x] Complete the full suite required by the Terminal upgrade contract and
      relevant native profiles; scoped/PrePush/PR passes alone do not close it.
      Record missing interactive time or native equipment as pending gates.

Exit: accepting source-bound correctness, native-platform, and paired performance
evidence, with original failures preserved.

### P6 — Admit and package the 1.0.2 runtime

- [x] Promote only the exact reviewed source/tool/overlay/dependency tuple.
      Rebuild Product via its canonical builder, generate the pairing header
      before compiling `Terminal.dll`, and verify non-force cache reuse plus
      forced offline rebuild behavior on both architectures.
- [x] Run focused tests on the exact Product built for admission. Bind the
      P5 paired result to the Product receipts. Repeat the required paired
      validation when build or runtime identities change and existing
      evidence cannot qualify the new Product.
- [x] Update `RuntimeDependencies.props` for actual added/removed notices or
      outputs. Keep staging/portable packaging driven by that same manifest.
      Verify clean extraction, no stale DLL/notices, exact binary identity, load,
      and terminal lifecycle for production x64/ARM64 ZIPs.
- [ ] Satisfy current unified CI: compiler-free PR checks do not waive local
      tests; both native Release test branches pass before production ZIP jobs.
      Preserve the shared-engine pin and explicit publication controls.
- [ ] Update normative Terminal/engine-decision, build/identity, testing, and
      portable contracts for durable changes; update tooling inventory/help/
      callers/cache closure and a dated change fragment. Never hand-edit the
      generated changelog or fold a feature's own fragment.
- [x] Verify runtime rollback to the P0 Product tuple. Freeze the admitted
      1.0.2 source, runtime pair, existing question presentation, notices,
      package receipts and acceptance evidence. Use that exact Product as
      the questions checkpoint's baseline and rollback target.

P6 closes when the 1.0.2 runtime Product passes its native, behavior,
package, speed and rollback gates. P6 records the runtime checkpoint's
acceptance in I59.

### P7 — Design and implement DxUi questions

- [x] Confirm the hosting design with the API 4 prototype in section 3.1.
      Verify modeless child hosting, DPI and theme, UIA provider navigation,
      registered messages, focus transitions, shortcut ownership and
      teardown in both Terminal hosts. Record whether the existing theme
      data suffices before considering any record extension.
- [x] Implement graphical unsafe-paste, clipboard-write, and hyperlink
      questions on the admitted 1.0.2 runtime. Bind input and completion to
      the current question and session. Verify that only authorized
      actions affect the clipboard, shell input and link launch.
- [x] Add targeted single-completion, inactive session, focus handoff,
      repeated Enter/Escape, prompt overlap, pending-payload, closing and
      reopening witnesses. Keep the old confirmation behavior available
      through the P6 rollback tuple.

### P8 — Qualify and admit DxUi questions

- [x] Qualify the exact DxUi Terminal Product on native x64 and ARM64
      with the admitted 1.0.2 runtime identity. Verify embedded and
      floating hosts and the no-activation cases in section 3.1.
      Qualify real keyboard, pointer, clipboard and assistive-technology
      focus using the governed desktop admission.
- [x] Compare question latency and idle/resource behavior against the
      admitted 1.0.2 Product with the same runtime and separate Terminal
      build receipts. Run the original end-to-end gate against the frozen
      pre-upgrade Product as specified in section 8.4. Keep both results
      and their original threshold, raw samples, behavior controls and
      exact executable identities.
- [x] Verify the final paired Product and portable ZIPs with the required
      native qualification. Exercise question-only rollback to the P6
      presentation and repeat the scoped behavior and package checks.
      Record stable 1.0.2 runtime identity and notices in both receipts.
- [x] Update the owning question interaction and user-guide contracts.
      Reconcile I51/I15/I56 boundaries, then move I59 to Done through its
      exact-path admission after both checkpoints pass. Update the index
      and preserve optional features as separately reviewed work.

P8 closes after the final Product passes question behavior, rollback,
package, and the original end-to-end speed gate. Publication follows the
separately authorized release workflow.

## 7. Unused interface and possible terminal improvements

### 7.1 What “unused” means here

The appendix inventories **every** target native symbol. Of 209 names, 67 still
match our existing required loader names; 142 are not currently loaded under
their 1.0 names. Some of those 142 are mandatory migration replacements, not new
features. Four old required names disappear entirely and are listed separately.
All five Wasm-only helpers are outside the Windows product boundary.

A loaded generic setter/getter does not mean every option is used. The appendix
also maps all terminal options and public data/option enum selectors. For example,
our plugin uses terminal getters for scroll state but registers none of the bell,
notification, progress, program-status, semantic-prompt, resize-window, or
render-hold callbacks at the reviewed source. Conversely, Terminal Find,
selection, history suggestions, bracketed paste, hyperlinks, Kitty still images,
and UI Automation already exist; do not present them as entirely missing.

The opportunities below are **optional design proposals**, not bugs and not
upgrade acceptance requirements. Effort is rough including behavior/perf tests:
S = hours, M = days, L = several days or more. Value/risk must be confirmed before
activation. Every accepted feature needs its own product behavior, shortcuts,
accessibility/localization, performance, privacy, and teardown decisions.

### 7.2 Grounded extension options

| Option | Public capability currently unused | Existing experience and possible improvement | Work, limits, and recommendation |
|---|---|---|---|
| E1 Native search model | `ghostty_search_*`, including next/previous selection, match and viewport getters | Find currently formats a bounded plain snapshot and filters off-thread. Engine search could navigate/highlight matches in scrollback using engine coordinates. | L, MED/HIGH risk. 1.0 search folds ASCII case only; current Find uses Windows ordinal case-insensitive matching. Retain the current Find path until a spike proves equivalent non-ASCII matching and navigation. Compare wrapping, live updates, cancellation, retention, and highlight accuracy. |
| E2 Rich selection gestures | `ghostty_selection_gesture_*`, line/output selection and selection adjust/order/contains helpers | Character/rectangle/word/all selection already exists. Shared gesture handling could add consistent triple-click line selection, extension, and platform repeat-distance behavior. | M/L, MED risk. Validate Windows double-click timing, drag threshold, autoscroll, high DPI, rectangles, and UIA mapping; avoid two competing gesture state machines. |
| E3 Prompt/output navigation | Semantic-prompt callback, prompt-delta scrolling, `ghostty_terminal_select_output` | Existing authenticated shell integration follows cwd and supplies history/path actions. Optional prompt markers could support previous/next command, selecting command output, and completion status. | L, HIGH risk. Preserve authenticated cwd/path trust; terminal-reported strings/exit states are untrusted content. Add shell/protocol support deliberately and bound retained markers. |
| E4 Progress and completion indicators | Progress/program-status callbacks, desktop notification and bell callbacks | Surface long-running command progress in a terminal tab or passive notification without requiring the user to inspect output. | M/L, MED risk. Define opt-in/coalescing, inactive-tab behavior, rate limits, notification ownership, and privacy. Never let child output activate windows or impersonate trusted app notices. |
| E5 Fewer repeated getter calls | Render/cell/row/terminal `*_get_multi` functions and `row_iterator_next_dirty` | Current renderer traverses the viewport and performs multiple per-cell calls. Batched reads or dirty-row preparation may reduce CPU. | M/L, HIGH rendering risk. Benchmark first; Direct2D redraw/device-loss, selection, cursor blink, theme and Kitty composition can require painting clean text. Preserve `begin_update`/`end_update` snapshot ownership. No promised speedup without paired evidence. |
| E6 Unified render-state image stream | `ghostty_render_state_image_*` iterator/getters and shared image layers | Existing Kitty path walks graphics placement/image objects and maintains a host conversion/upload cache. Render-state images may simplify coherent frame capture and layer ordering. | L, HIGH risk. Prove equivalent placement, clipping, pending/stale generation, memory, virtual/relative placements, and teardown behavior before replacing the working pipeline. |
| E7 Animated Kitty graphics | `ghostty_kitty_graphics_animation_tick` plus generation tracking | Current host loads still-image/placement APIs and does not drive animation ticks. It could support animation without a separate decoder model. | L, HIGH memory/CPU risk. Add an owned timer/scheduler, hidden-tab suspension, frame/cache bounds, deterministic timing, cancellation, and native GPU/perf coverage. Not enabled by upgrading the DLL. |
| E8 Better key composition metadata | Consumed-modifier and composing setters, event getters | Current key encoding already handles UTF-8, modifiers and IME in host code. Additional metadata may improve AltGr/dead-key/Kitty-keyboard edge cases. | M, MED risk. First characterize current layouts and IME; adopt only when it fixes a demonstrated mismatch. Do not claim the present IME path is missing. |
| E9 Protocol-aware focus, theme, and size | Focus/color-scheme/size-report encoders and size/color callbacks | TUI applications could receive correct focus transitions, light/dark answers, and pixel-size reports. | M, MED risk. Gate on terminal-requested modes and actual focus/theme state. Avoid duplicate replies or output on unsupported modes; theme changes must respect explicit application colors and high contrast. |
| E10 Lower inactive-session memory | Compression activity/compress APIs | Many open terminal tabs can retain scrollback. Background compression could reduce private bytes. | L, HIGH latency risk. Measure compression/resume latency, memory, tracked refs, cancellation, UIA/Find snapshot interaction, and active typing. No UI-thread compression. |
| E11 Export/copy richer content | Formatter VT/HTML modes, extras, writer/allocated formatting | Copy currently produces bounded plain text; formatted export could preserve colors/hyperlinks or create an explicit terminal transcript. | M/L, MED/HIGH risk. Explicit user action and destination, safe HTML/URI handling, bounded streaming, clear sensitive content policy. Plain copy remains unchanged. |
| E12 Session snapshots and continuation | Snapshot encoder/decoder and continuation APIs | Could support explicit save/reopen or diagnostic replay of terminal state. | L, HIGH risk. Review decoder limits/version compatibility and shell/process semantics; restoring screen bytes does not restore a trusted live process. No automatic persistence of terminal/clipboard/secrets. Defer until product/privacy design. |
| E13 Unicode/cell geometry tools | Codepoint/grapheme width, direct grid/style/row getters | Could help UIA navigation, selection geometry, or renderer diagnostics agree with engine cell widths. | M/L, MED risk. Reuse engine widths without replacing DirectWrite glyph shaping. Cover combining clusters, wide cells, emoji, RTL limitations, and DPI. |
| E14 Palette utilities | Color parsing/default/generation/luminance/contrast APIs | Could help terminal palette import or readability validation of custom terminal themes. | M, MED risk. Shared theme helpers remain authoritative; do not create a second application color engine or bypass high contrast. Requires a specific user-facing palette workflow first. |
| E15 Host-provided paste integration | `ghostty_terminal_paste` and MIME-aware readers | Current unsafe-paste confirmation and bracketed encoding work. Public paste orchestration could simplify future typed paste/MIME support. | L, HIGH clipboard risk. Preserve consent, size limits, asynchronous ownership, input ordering, and forbidden read policy; never add a second unreviewed clipboard route. |
| E16 Diagnostics and protocol building blocks | Standalone OSC/SGR parsers, system log hook, type manifest, reset/write-until | Useful for bounded developer diagnostics, ABI probes, or explicit transcript processing. | S/M for diagnostic probes, larger for product use. Full terminal ingestion already parses OSC/SGR; do not parse every stream twice or log payloads. `ghostty_type_json` is a strong fit for validation, not a terminal feature. |

For a later selected feature, record its owning files/tests, p95 and retained
memory metrics, host trust boundaries, and teardown proof before implementation.
### 7.3 Released changes and adoption order

Use these upstream changes to choose focused migration witnesses.
[Upstream release notes](https://lib.ghostty.org/vt/release-notes.html) · [Tagged source comparison](https://github.com/ghostty-org/ghostty/compare/vt-1.0.0...vt-1.0.2)

| Release change | RedSalamander coverage or follow-through |
|---|---|
| 1.0.0 stable API, updated buffering and row/style paths | Use the frozen 1.x C declarations through the compatibility adapter and confirm exact Windows pairing. Characterize mixed-width and ANSI-dense output, blank-region clearing, terminal column editing, and Kitty placement/eviction order against the incumbent. |
| 1.0.1 redraw and resize | Exercise a full-line prompt during a width change and a combined more-rows/fewer-columns resize with scrollback. Compare the combined resize against the intended one-axis sequence. Assert correct prompt and scrollback after redraw. |
| 1.0.1 render failure and image replacement | Inject a render preparation failure and verify the next successful update rebuilds the dirty rows. Observe actual frame and generation output while a chunked image replacement preserves the previous image and then promotes the complete replacement. |
| 1.0.1 bounded scrollback, restore capacity and parsing improvements | Benchmark explicit line and byte caps in separate paired rows. Record the existing Product limit behavior. Include invalid UTF-8 recovery, style-heavy CSI, enum-key lookups and render-state completion. Revisit restored-page allocation with snapshot work E12. |
| 1.0.1 Windows and platform packaging | Verify upstream relocatable GNU Windows x64/ARM64 packages as reference inputs, and qualify RedSalamander's MSVC pair from its own source build. Record Linux glibc, Darwin static linking and AVX-512 system-simdutf changes as platform/configuration-specific. |
| 1.0.2 mouse encoder | Verify the new sync/reset behavior in ABI fixtures. Later enable same-cell tracking only for cell-based reports with a correct consumed-with-zero-bytes outcome. Keep tests for Shift selection, SGR pixel motion, resize, mode changes, and press/release order. |
| 1.0.2 grapheme width | In grapheme mode, cover skin-tone sequences on a text-default base. Assert two-cell geometry and check screen rendering, copy, selection, and UIA together. Keep the engine's measured grid width as the source for those boundaries. |
| 1.0.2 Kitty drag/drop | The C API ignores OSC 72, including queries. Exercise the child application's fallback and make host drag/drop semantics a separate product decision. |
| 1.0.2 line insert/delete with margins | Preserve soft wraps, OSC 133 prompt marks, and Kitty Unicode placeholders when rows move. Scroll rows vertically inside left and right margins as in side-by-side tmux/Neovim splits. Measure styled row moves and include width-changing page clones and resize integrity in the upstream suite. |
| 1.0.2 snapshot restore | Verify upstream pending-wrap restoration for both active and saved cursor with a right margin. If E12 adds product restore, repeat those tests through its bounded decoder and versioned format. The fix preserves the existing snapshot format. Current render/text snapshots use different product paths. |
| 1.0.2 cursor, hyperlink and erase speed | Compare CR and absolute-column streams, hyperlink-heavy output, and erase-heavy redraws against the incumbent. Prove matching final cells, links, style and update work. |

Prioritize later product improvements in this order.

1. **Mouse report deduplication.** `Terminal::encodeMouse` already syncs mode
   and size per event. Its boolean result treats zero bytes as unhandled.
   Separate consumed-without-output, forwarded, and unhandled input before
   enabling tracking. Measure host/PTY bytes per motion and input-to-frame
   latency under the same scripted movement.
   [Current encoder and return handling](../../../Plugins/Terminal/TerminalVt.cpp)
2. **Prompt navigation and output selection (E2/E3).** Start with
   previous/next prompt, line selection and copy command output. Retain the
   authenticated cwd and shell trust path. Treat OSC 133 marks as terminal
   content metadata and use DxUi for any RedSalamander-owned chooser or
   question.
3. **Search and rendering prototypes (E1/E5).** Compare native search with
   current ordinal case-insensitive Find for non-ASCII matching, scrollback
   coordinates, highlights and cancellation. Keep Find as the working path
   while the gap remains. Profile dirty-row preparation, terminal lock hold,
   DirectWrite work and image upload before selecting a renderer change.
   In-process `*_get_multi` calls alone have no demonstrated speedup.
4. **Other focused opportunities.** Consider passive command progress (E4),
   focus/theme/size reporting (E9), and composition improvements (E8) after
   collecting a concrete user scenario. Gate scrollback limits and inactive
   compression (E10), unified and animated Kitty graphics (E6/E7), richer
   export (E11), session restore (E12), geometry/palette work (E13/E14),
   MIME paste (E15), and diagnostics (E16) on their own behavior, resource,
   and performance evidence. Every user question follows section 3.1.

## 8. Validation and acceptance matrix

### 8.1 Required evidence by boundary

| Gate | Evidence required | Acceptance / negative controls |
|---|---|---|
| Runtime provenance/release | Verified tag/commit/tree, repeat downloads, signed source/checksum/deps, complete diff scope | Correct `vt-1.0.2`, with negative controls for invalid signatures, moved refs, app tags, wrong archive/deps and stale descriptors. |
| Runtime archive and offline build | Member manifest, reviewed Git-to-release comparison, normalized overlay delta and locked bundle contents | Enforce pristine extraction and exact patch scope. Validate member and license hashes, reject stale or unapproved data, and prove clean forced offline materialization. Keep legacy Git input coverage. |
| Header/API inventory | Regenerated function/type/enum/macro/selectors inventory and reviewed used data types | All 71 incumbent requirements disposed; removed names absent from new lookup table; no private/public collisions. |
| Native ABI | MSVC caller plus actual Zig DLL, native x64 and ARM64 | Sizes/alignments/offsets, enums/flags, callback calls, strings, alloc/free ownership, getters, buffer query/retry, new return values. No Windows pass inferred from Linux goldens. |
| Build/runtime identity | Clean, reuse and offline forced builds; actual PE/import/export/size/hash identities | Zero actionable warnings/errors in required first-party profiles; no unknown imports/exports; exact generated pair; mismatched or missing/corrupt DLL fails safely. |
| Feature admission | Version/pre-release and `build_info` feature queries | Required disabled feature fails initialization even when symbol exists; optional unsupported feature stays unavailable. |
| Formatter/selection/render | Real styled/Unicode/selection snapshots, plain copy, Find, UIA, scrollbar/cursor/image output | Deleted layouts gone; new flags preserve appearance; copy cannot narrow subsequent Find/UIA; snapshots show the newest completed generation. |
| Key/mouse/paste | Existing terminal contracts plus failure paths | Application modes, UTF-8/IME, modifiers, repeats/releases, mouse reports, bracketed paste, unsafe paste, buffer bounds and scroll status. |
| DxUi questions | Real controls in embedded and floating hosts, with safe no-activation fixtures and separate authorized real focus coverage | Unsafe paste, clipboard writes and hyperlink questions show one scoped UIA-accessible surface. Verify mouse, keyboard, cancellation, child output during the question, session races, and exact PTY isolation. |
| Versioned VT behavior | Predeclared release-note fixtures and independently known expected results | Reflow, render recovery, image replacement, soft wraps, prompt marks, Kitty placeholders, mode-2027 widths and OSC 72 fallback. Untimed control digests remain exact. |
| Clipboard policy | Engine gate plus production callback/consent tests | No reads; Kitty rejects before buffering; OSC 52/1337 policy intact; 256 KiB boundaries; one reply; rollback/close with pending prompt. |
| Kitty retention/decoder | Allocator-observed map bytes and real production capture/conversion | Typed metadata and pixel reads, first-error count, pending/ready replacement, exact count/byte admission, pin ownership, relative parents, bounded PNG/RGBA, generation/cache invalidation, and cancellation/teardown. |
| Lifecycle/concurrency | Initialization-stage fault injection, repeated close/reopen, active output/PNG callback, late payloads | All objects/workers/callback users released at quiet point; no deadlock, module use after unload, leaked pin, stale HWND delivery, or independently killed process. |
| Original end-to-end speed | Original Product paired against the runtime Product at P5/P6 and against the final DxUi Product at P8. Same-machine test-enabled Release with exactly 200 samples per existing gate metric | Both comparisons use `ceil(original Product p95 × 1.10)` per metric, matching control digests and complete raw, memory and Kitty evidence. |
| Question performance | Admitted 1.0.2 Product and final DxUi Product with the same runtime identity and separate Terminal receipts | Compare question latency, redraw/idle work, and bounded resource use with the same outcomes. This comparison provides attribution for the question change. The original end-to-end gate remains required. |
| Product integration | Affected iteration, PrePush obligations, required Full, native Debug/Release and applicable ASan | Original failed evidence retained; missing foreground/hardware/native cases pending; source/build/scope receipts exact. |
| Product packaging and rollback | Independent x64/ARM64 Product and rollback receipts for both checkpoints | Each deliverable and rollback package has an exact runtime pair, complete notices, and a clean extraction/lifecycle witness. Both native Release branches pass before each production packaging step. |

Any optional improvement later activated adds its own behavioral and performance
gate; its absence is not a failed upgrade.

### 8.2 Existing commands to reuse

These are **future execution commands**, not results. Resolve tool versions,
candidate paths, and the already marked sandbox before use. Candidate build
input/output locations stay repository-local; runtime test archives stay under
the selected marked sandbox and are published with the existing archive tooling.

```powershell
# Read-only planning; does not authorize a build or native test during this proposal.
.\Test-Changes.ps1 -Explain

# Once exact library-aware candidate observation/review support is implemented:
.\Tools\Get-GhosttyTerminalRuntimeStatus.ps1 -Mode Candidate -CandidateCommit 573c4a21e02311ae87844af26b6a7a179f82858e -PassThru

# Explicit isolated candidate inputs; never a fallback to Product.
.\Tools\Build-GhosttyTerminalRuntime.ps1 -Platform x64 -CandidateLockPath .build\TerminalEngineUpgrade\573c4a21e02311ae87844af26b6a7a179f82858e\candidate.lock.json -CandidateOutputRoot .build\TerminalEngineUpgrade\573c4a21e02311ae87844af26b6a7a179f82858e\x64 -Force -PassThru
.\Tools\Build-GhosttyTerminalRuntime.ps1 -Platform ARM64 -CandidateLockPath .build\TerminalEngineUpgrade\573c4a21e02311ae87844af26b6a7a179f82858e\candidate.lock.json -CandidateOutputRoot .build\TerminalEngineUpgrade\573c4a21e02311ae87844af26b6a7a179f82858e\ARM64 -Force -PassThru

# After implementation: execute the affected plan, then account for PrePush.
.\Test-Changes.ps1
.\Test-Changes.ps1 -Mode PrePush

# Full is required by the Terminal upgrade contract. Foreground coverage needs
# agreement to the run time and the runner's Interactive option, not inferred consent.
.\Tools\Run-AllTests.ps1 -Suite Full -ValidationMode Fresh

# Documentation/tooling integrity; these do not qualify native behavior.
.\Tools\Get-SpecInventory.ps1 -FailOnFindings
.\Tools\Get-ToolInventory.ps1 -Validate
.\Tools\Test-Changelog.ps1
```

Use `New-GhosttyTerminalRuntimeCandidateReview.ps1` and
`New-GhosttyTerminalRuntimeCandidateOverlayReview.ps1` with their documented
required paths/descriptor/concern arguments; do not bypass them with a hand-edited
candidate lock. `PluginContractTests.exe --terminal-selftests` is the existing
focused plugin route. `--terminal-vt-upgrade-corpus <archive-directory>` is the
test-enabled Release corpus route. The paired acceptance command is
`Tools/Test-TestRunArchive.ps1 -BaselineRunPath <product-run> -CandidateRunPath <candidate-run>`.
Use actual owned sandbox run paths; placeholders here are not invented run IDs.

The existing tooling suite includes `TerminalPluginSourceContracts.Tests.ps1`,
`TerminalRuntimeExportIdentity.Tests.ps1`, `TerminalEngineRuntimeImportPolicy.Tests.ps1`,
and the current Ghostty tests discovered under `Tools/Tests`. Select tests from
the governed impact plan and changed module contracts; do not execute sealed
historical engine-selection tooling as if it qualified the current product.

### 8.3 Evidence packet and limitations

Use the [curated evidence contract](../../Testing/Testing_RunEvidence.md#curated-repository-archives)
and publish new Terminal evidence under
`Measurements/TestRuns/<Profile>/Terminal/<RunId>/`. Retain source, lock,
overlay and dependency digests, exact candidate descriptors and receipts,
signature verification, native ABI layouts and call results, upstream
suite outcomes, raw timing and control records, graphical-question
witnesses, resource counters, and portable manifests and smoke results.
Preserve existing historical `Specs/TestRuns` evidence and original failures.
Archive synthetic fixture IDs or digests and sanitized counters. Keep live
terminal text, clipboard data, personal paths and command lines out of the
archive.

Upstream acceptance of Windows x64 does not replace native Windows ARM64
qualification. The announcement describes ARM64 build coverage, while the
packaging platform table is more conservative about its tier. Our own native
ARM64 acceptance remains required under either description.

### 8.4 Detailed speed review and Windows measurements

#### Previously measured in RedSalamander

[I51's 2026-10-28 x64 Release pair](../WIP/Terminal_Ghostty140_Integration_2026-10-28.md)
measured the previous Ghostty runtime migration, including Zig 0.16.0 to
0.17.0. Each metric had 200 raw samples. The pair validator accepted these
numbers under the ceiling for that comparison.

| Historical metric | Previous Product p95 | Ghostty 1.4.0 candidate p95 | Elapsed-time change |
|---|---:|---:|---:|
| VT write | 2,198 µs | 1,108 µs | −49.6% |
| Snapshot copy | 11,333 µs | 3,776 µs | −66.7% |
| Hosted Direct2D render | 29,944 µs | 30,135 µs | +0.6% |

This is a prior measured result with different source/tool/runtime identities.
It shows that faster engine and snapshot work can coexist with similar
hosted render time. Establish a fresh 1.4.0-source Product baseline at P0.
Treat 1.0.2 Windows speed and the cost of the new graphical surface as open.

#### Upstream measurements and where to expect an effect

These figures describe upstream workloads and platforms and guide fixture
selection. Windows performance claims use the product comparisons below.
Measure each workload independently before attributing an end-to-end change. [Upstream 1.0.1 and 1.0.2 measurements](https://lib.ghostty.org/vt/release-notes.html)

| Upstream change | Reported workload and result | Windows relevance and proposed witness |
|---|---|---|
| 1.0.0 pre-stable-to-stable VT core | Source changes batch SGR attributes, pack styles, reuse page capacity, handle mixed-width print runs, and skip blank work. | Establish same-stream Windows ASCII/Unicode, ANSI-dense, hyperlink and blank-region rows. These gains may already overlap the later parser and blank-row changes. [Pre-stable to stable diff](https://github.com/ghostty-org/ghostty/compare/v1.4.0...vt-1.0.0) |
| 1.0.1 line-limited scrollback | Upstream reported 298 → 1,983 MB/s on Linux and 2,214 → 4,093 MB/s on macOS with a 1,000-line cap. Avoiding repeated decommit/page faults was the mechanism. | Product construction currently uses the runtime defaults. Characterize those first, then compare explicit line and byte caps in separate rows with equivalent retention intent. Record committed memory, faults and retained rows as well as MB/s. [Current Terminal initialization](../../../Plugins/Terminal/Terminal.cpp) |
| 1.0.1 UTF-8 and CSI | Upstream reported 6–10% for input containing invalid UTF-8, and up to 5% for style-heavy streams from faster CSI parameter parsing. | Replay identical valid UTF-8, invalid UTF-8 with fixed recovery points, and SGR/CSI streams. Match final graphemes and styles, then report VT write throughput and tail latency separately for each. |
| 1.0.1 render completion and enum validation | Lower per-segment render completion cost and simpler enum checks. Upstream gives no separate percentage for these changes. | Attribute begin/end-update, dirty-row preparation, and supported/unsupported key lookups separately from DirectWrite and GPU upload. Keep the failed-update recovery test outside the steady-state timing sample. |
| 1.0.1 full pooled page after snapshot restore | A first post-restore write can use existing capacity. | Measure first write and allocation after restore only if E12 becomes a product feature. The present snapshot-copy metric covers Terminal rendering/text state. |
| 1.0.1 platform-specific changes | Upstream glibc results include ASCII gains of 23% on ARM64 and 10% on x64 and faster resizes. Darwin static linking and AVX-512 system-simdutf changes also landed. | These rely on other platform/runtime configurations. The Windows comparison uses the MSVC target and the existing disabled-SIMD setting. |
| 1.0.2 styled insert/delete lines within margins | Upstream x86-64 1,716 → 936 ms and M1 Pro 1,100 → 695 ms, about 45% and 37% less elapsed time on the stated workload. | A targeted two-pane tmux/Neovim-style trace is the strongest candidate for visible improvement. Hold row, style, wrap, prompt marker and placeholder expectations constant. Report operation rate and input/output-to-frame tail latency. |
| 1.0.2 OSC 8 hyperlink hashing | Upstream reported about 1.3× throughput on a recursive hyperlink listing. | Replay a synthetic path listing with many repeated and distinct OSC 8 targets. Measure engine write throughput, retained page bytes, redraw, and link lookups separately. |
| 1.0.2 CR and absolute column moves | Upstream reported up to 6% for scrolling streams after avoiding repeated row lookup for CR, CHA and HPA. | Replay CR progress redraw and absolute-column streams with fixed cursor and visible-cell results. Separate terminal processing from wake/paint coalescing. |
| 1.0.2 blank-row erase | Upstream reported 3–6% on erase-heavy streams from skipping blank rows and releasing styles in runs. | Compare blank and styled redraw fixtures and verify equal final cells, colors and redraw work. |
| 1.0.2 same-cell mouse tracking | Preserves encoder state across unchanged sync/size updates. Eliminates duplicate cell-motion reports when tracking is enabled. | In a separate opt-in pair, count motion events, accepted events, and PTY bytes. Measure cross-cell and same-cell scenarios, SGR pixel mode, size/mode transitions, Shift selection and press/release order. |

#### Windows comparisons and metrics

- **Carry the same original gate through both checkpoints.** At P0 freeze
  the pre-upgrade Product with its Ghostty 1.4.0-source runtime, receipts,
  exact corpus and raw baseline. At P5/P6 compare that Product with
  the 1.0.2 runtime Product using the current presentation. At P8 compare
  the same original Product with the complete 1.0.2 + DxUi candidate.
  For both gates calculate each ceiling from the original Product's p95.
- **Measure question changes with the runtime held fixed.** At P8 compare
  the admitted P6 Product with the DxUi candidate using identical 1.0.2
  runtime, dependencies, session script, input and question outcomes, and
  distinct Terminal build receipts. Use scoped question timing evidence
  for this comparison. The existing upgrade-pair validator requires
  distinct runtime identities.
  [Pair validator](../../../Tools/Modules/Testing/TestRunArchive.psm1)
- **Preserve claim-bearing conditions.** Run each architecture natively on
  its own same Windows machine, with the same test-enabled Release profile,
  CPU/power mode, compiler configuration, fixture bytes and timing points,
  host, DPI, theme/font, and display conditions. Verify that each timed
  frame finishes drawing and submits its presentation. The owner
  approved the move from the original HWND render target to flip
  presentation on 2026-12-07.
  Record the effective backend on each native host and keep the original
  baseline, corpus, frame boundary and ceilings when comparing backends.
  Verify the compatibility renderer where hardware flip is unavailable,
  and exercise flip creation, drawing and resize on both architectures.
  Freeze warmup
  and trial order and alternate the pair when collecting repeat evidence.
  Record cold initialization separately. Keep every raw sample and
  original failure. Repeat noisy pairs with their controls when the
  supported result is inconclusive.
- **Keep the existing gate.** Record exactly 200 ordered raw samples each
  for timed VT write, snapshot copy and steady-state hosted render. Use the
  owning paired validator for nearest-rank p50/p95 and
  `ceil(original Product p95 × 1.10)` per metric at both gates. Reuse the
  original ceiling explicitly in the final record. Keep the authoritative
  corpus, exact untimed PTY/snapshot controls, bounded named deltas and
  receipt checks. Bind a cross-source pair through both retained build paths.
  The validator verifies each source commit, native architecture, runtime
  identity and exact artifact bytes. Use the same frozen incumbent at P8
  and retain its original raw samples and ceiling. The corpus runner and
  evidence schema support native x64 and ARM64. Keep targeted timing rows
  outside the admitting corpus until reviewers accept their fixtures and
  delta policy.
  [Terminal corpus and gate](../../Terminal/Terminal_EmbeddedPlugin.md#vt-runtime-upgrade-comparison-corpus)
- **Attribute engine, host, and end-to-end work.** For engine-only rows,
  report input bytes or operations per second, wall time and owner CPU.
  For hosted rows, record terminal-lock hold/wait, snapshot preparation
  before and after releasing the lock, DirectWrite/D2D work, and GPU
  submission or completed draw at the defined boundary. Reuse
  `terminal.render.frame_us`, `terminal.frame_total_us`,
  `terminal.input_to_frame_us` and `terminal.output_to_frame_us` where their
  existing timing boundaries apply. A completed draw is the metric here.
  Measure presentation separately for any display-latency claim.
  [Current host timings](../../../Plugins/Terminal/TerminalVt.cpp)
- **Measure graphical questions without human wait time.** Use synthetic
  open/answer/dismiss actions. Time admitted request to first completed DxUi
  draw, action to committed result or cancellation, and close to quiet.
  Exercise output arriving while a question is open. Count queue depth,
  allocation and wakeups, repaint/submit counts, and pending payload bytes.
  Compare active, idle, hidden, and close states. Preserve existing
  event-driven idle behavior and verify focus neutrality for hidden hosts.
  Keep real keyboard, pointer, clipboard, and UIA focus validation within
  the existing desktop admission rules.
- **Bind gains to equivalent work.** Keep eligible rows/cells, bytes,
  PTY responses, visible image generations, submitted frames, outcomes,
  and resource counters for each row. Reuse Kitty capture-lock,
  conversion, upload, cache, pinning and queue metrics. Track working set,
  private bytes, retained scrollback and temporary peaks in the bounded
  multi-tab and image-replacement rows. Report absolute and percentage
  changes, p50/p95, work units, and sample spread. Escalate a repeatable
  regression under the existing performance contract.
  [Performance and resource policy](../../Core/Core_PerformanceAndResources.md)

## 9. Risks, stop conditions, and rollback

| Risk | Consequence | Control |
|---|---|---|
| Old/new DLL/header mix | Symbol failures or type confusion behind generic getters | Exact raw pair, complete rebuild, version/features and negative load tests. |
| Private enum collision | A placement value may be interpreted as a resize callback | Check every public value and sentinel in each enum. Verify chosen private assignments with C/Zig and native behavior. |
| Mechanical overlay rebase | Loss of newer relative-placement/ownership fixes | Rederive invariants against 1.0; preserve upstream changes; allocator/pin tests. |
| Question UI changes keyboard, focus or PTY semantics | A confirmation response can reach the shell or a stale pane can act on a different session | Use one DxUi result bound to the owning request and prove focused UIA, PTY, cancellation and ownership behavior. |
| Copy formatter state leaks | Find/UIA/export sees only a previous selection | Restore options or use separate owned formatter; sequential interaction tests. |
| Resource-limit regression | Unbounded placement/frame/map retention | Exact allocator-backed counters, all entry paths, high-water and teardown tests. |
| Release/version ambiguity | Dev/app source mislabeled as stable 1.0 | Signed source + LIB_VERSION + typed release identity + runtime check. |
| Archive/build-system drift | Wrong graph, dependencies, flags, notices or stale cache | Fresh isolated builds and complete dependency/cache closure. |
| Performance comparison drift | Apparent gain hides changed formatting/capture work. Successive thresholds could also compound. | Freeze the original Product corpus, controls and raw p95. Use that ceiling at runtime and final admission, and the admitted runtime only for the same-runtime question comparison. |

Stop the runtime checkpoint when provenance, archive/overlay identity,
required features, native ABI, resource bounds, correctness, Full, paired
speed, or package acceptance fails. Stop the questions checkpoint for a
host/UX, PTY, focus, UIA, resource, timing, package or rollback failure.
A missing desktop lease holds the cases that require it. Preserve all
failure evidence and advance independent work under its own gates.

### 9.1 Runtime rollback

Restore the P0 **complete incumbent tuple** together. It includes the
source, tool and dependency lock, overlay, matching `Terminal.dll` and
private runtime DLL, generated pairing header and identity, notices, and
build/package receipts. Revalidate exact-pair load, lifecycle, portable
extraction and the deployed confirmation behavior. If the questions
checkpoint has landed, unwind it or rebuild a compatible incumbent host
before replacing the runtime pair.

### 9.2 DxUi questions rollback

Restore the P6 question presentation, routing, resources and matching
Terminal/plugin build from the admitted 1.0.2 checkpoint. Rebuild and
restage its **exact 1.0.2 pair** using that checkpoint's runtime, lock,
overlay and notices. Quiesce question callbacks and pending requests,
restore focus only when still owned, and verify both host surfaces, PTY
input/clipboard/link behavior, unload and clean package staging.
Keep the P6 runtime receipt and the P8 failure evidence.

## 10. Recorded and remaining decisions

### Decided

- **D1** selects `libghostty-vt 1.0.2`, one I59 plan, separate runtime and
  DxUi question qualification and rollback, and the original end-to-end
  performance ceiling for the final Product.
- **D7** requires graphical DxUi controls for every RedSalamander-owned
  Terminal question, in both hosts. The initial scope covers the three
  existing confirmations.

### Resolve at the owning checkpoint

| Decision | Checkpoint and recommended treatment |
|---|---|
| D2 Source and dependency distribution | P1/P2. Use signed 1.0.2 source and bundle inputs, authenticated Git review, verified staged members, and package-level identity and notice receipts. Record the schema and cache design before building. |
| D3 Private controls | P3. Keep the placement and clipboard invariants. Choose the probed local block or the verified fallback assignments and record the build-hunk disposition. |
| D4 Compatibility and CPU | P2/P4. Keep the existing SIMD-disabled baseline and verify the intended feature set. |
| D6 Native acceptance | P5/P8. Set up real x64 and ARM64 product and paired performance evidence, plus the required ABI and packaging checks in their owning checkpoint. Reserve foreground tests through the run-time desktop lease. |
| DxUi hosting and theme | P7. Prove a modeless child `WindowHost` on the pinned API 4 surface, including owned focus and UIA. Prefer current theme inputs and review a record extension only when a required value is missing. |

Resolve each design choice before its dependent work. Baseline capture
and source verification can proceed once execution is authorized.

### Later product work

**D5** follows qualification. Evaluate mouse deduplication first, then
prompt navigation and output selection. Keep the Unicode-aware Find spike
and the rendering profile as the next evidence-driven options in section
7.3. Re-diff the affected ABI inventories against any future exact tag
and document the checked tables in the retargeting record.

## 11. Completion checklist and review evidence

### Proposal deliverable

- [x] Resolve the current pin and exact 1.0.2 library release independently of app versioning.
- [x] Compare the complete public header/native symbol surface and current loader.
- [x] Identify concrete ABI/source incompatibilities and the private option collision.
- [x] Explain each existing patch concern and evidence needed for its disposition.
- [x] Inventory unused APIs and bounded, separate experience opportunities.
- [x] Define ordered work, validation, stop/rollback and normative closeout requirements.
- [x] Record the owner's target and DxUi graphical-question direction dated 2026-12-05.
- [x] Review the 1.0.1/1.0.2 changes and prioritize RedSalamander follow-ups.
- [x] Record separate checkpoint acceptance and rollback, the archive input checks,
      and the original end-to-end speed gate.
- [x] Record execution authorization on 2026-12-05. Resolve remaining choices
      at their owning checkpoints.

### Implementation evidence on 2026-12-05

Execution is authorized on `ej/i59-libghostty-vt-1.0.2`. The worktree starts
at `c3d4f3b880a75c06eb977789e363c20d1188c553`. The runtime checkpoint is
active and the DxUi checkpoint follows P6.

- **P0, x64.** The incumbent test-enabled Release build has receipt
  `323363d8ef096364d72404225f4784c0bfe4161053fa1e95630c0d8b9afd648f`.
  Its immutable copies, runtime identity, headers, notices, build receipts,
  lock and overlay are recorded in the local `.build/I59` rollback packet.
  The original corpus passed and its three-file archive validated.
  [Incumbent x64 evidence](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_105101_i59-incumbent-x64/results.json)
- **P1/P2, archive evidence.** The annotated tag points to the exact recorded
  descendant. Minisign 0.12 verified the checksum manifest and both archives
  against the Ghostty release key. Independent repeat downloads matched.
  The source archive has 1,405 files. All 1,404 retained Git files have the
  same bytes, and the release packager adds `LIB_VERSION`. The archive omits
  4,605 Git paths, including the two legacy Windows fuzz paths. The bundle
  has 422 files in five package directories. simdutf is vendored in the
  source archive. The preflight validates member and license hashes, stages
  both trees in a new directory, applies the exact overlay, and verifies the
  patched inventory.
  [Candidate input identities](../../../External/TerminalEngine/GhosttyVtReleaseCandidate.v1.json)
  [Archive checker](../../../Tools/Test-GhosttyVtReleaseArchives.ps1)
  A repeat from the current lock verified the three signatures, both
  independent downloads, Git member and pruning identities, both archive
  inventories, and the complete patched inventory. The report is
  `.build/I59/vt-1.0.2/confirmed-20261205_173958/verification.json`.
  Both cited upstream ancestry checks agree with the lock-bound advisory
  disposition for the exact source commit.
  An offline recheck verified the original signatures, archive and Git
  inventories, and patched source. The seven rejected inputs covered a
  modified signature, application tag, prerelease version, wrong
  dependency digest, oversized and truncated checksum manifests, and wrong
  review commit. The report is
  `.build/I59/archive-negatives-2fa45e2258df48a8827a6592ac33837f/verification.json`.
  The archive suite passed ten tests, including independent rejection of
  a missing `LIB_VERSION`, the Git development version, and the Ghostty
  application version in place of the stable VT release. Both native
  Product pairs passed the loader check for the runtime version string
  and numeric header version.
  The combined archive, status, lifecycle, candidate review and overlay
  suite passed all 106 cases on 2026-12-07. It covers the network-free
  Locked route, moved tags, stale descriptors, package and notice identity,
  and isolated staging. The result is retained in
  `.build/I59/x64-flip-portable-af61a1241/archive-contract-results.json`.
- **P3/P4, runtime diagnostics.** The overlay uses terminal options 49 and
  50 and Kitty data keys 3 through 6. The 1.0.2 type registry also needs
  `GhosttyKittyPlacementLimits` to describe the private option. Fresh Zig
  0.17.0 `--system` builds with `ReleaseFast` and SIMD disabled produced a
  2,014,208-byte x64 DLL and a 1,771,520-byte ARM64 cross-build DLL. Each has
  the same 209 exports, name-set digest
  `95dfe304f34c8e3f845985ab6e88121c82e8242d9505c9f3e3de91c4c1996bda`, and
  the incumbent import-module set. The x64 vcruntime140 import list adds
  `memset`. The x64 DLL reproduced its raw hash, reported 1.0.2 and the
  required feature and optimization flags, and matched MSVC in 26 layout
  checks. The x64 private option probe validated the default caps, a lower
  cap and reset, and the clipboard-write option setter. Later Product ABI
  and native acceptance evidence is recorded below.
  A native x64 test on a fresh instance of the verified applied archive
  measured placement-map bytes through an independent Zig allocator.
  Accounting matched through six capacity growths, count-limit rejection,
  empty retained capacity of 22,808 bytes, and complete teardown. The
  filtered VT build passed 113 steps and 72 tests, including the public
  resize-window callback witness. The probe source and log are under
  `.build/I59/placement-observation-ff2a089998624f3397428cd53f1c5742/`.
  The checked-in witness then passed in a local x64 exercise of the test
  step and on hosted native ARM64. Both measured six growths and 22,808
  retained bytes. The ARM64 product artifact records hashes for the
  witness, patched storage source, and paired runtime. The updated branch
  passed 172 local runtime and archive contracts and all 43 Release
  workflow contracts.
- **P5, upstream x64 suite.** The patched archive passed all 113 build
  steps for `test-lib-vt` with Windows MSVC x64, Zig 0.17.0, SIMD disabled and
  the reviewed `--system` package closure. Debug reported 7,249 passes and
  72 upstream skips. The initial ReleaseFast test compile hit the suite's
  `slow_runtime_safety` assertion. Keep this upstream suite in Debug and
  run the separate Product speed comparison in test-enabled Release.
- **P6, staged x64 rollback rehearsal.** Incumbent Terminal rejected the
  swapped 1.0.2 DLL. Restoring all 231 files of the frozen test-enabled
  Release copy restored the exact hashes. The hidden corpus then passed and
  reproduced the incumbent PTY and snapshot digests. The Product rollback
  rerun and portable package checks are recorded below.

| Original x64 gate metric | p95 (µs) | Candidate ceiling (µs) |
| --- | ---: | ---: |
| VT write | 892 | 982 |
| Snapshot | 3,619 | 3,981 |
| Hosted render | 6,798 | 7,478 |

Native ARM64 baseline and candidate runs remain required. Compare each native
candidate against the original baseline for its own host and architecture.
The comparison accepts cross-source pairs with both retained, verified build
receipts and keeps the existing corpus, control digests, sample count, and
p95 ceiling. Run the same original gate again for the final DxUi Product.


### Runtime integration and qualification on 2026-12-05

The `98ef8c72a1b5095afc54995d6ead071b93a7324a` checkpoint builds the private
VT 1.0.2 runtime through the ordinary Product entry point. The x64 offline build
and warm reuse checked the signed release archive hashes and produced the exact
reviewed DLL with 209 exports. The upstream x64 check validated all 217 ABI types.
The x64 Release ABI and behavior run passed 177 deterministic self-tests,
including the selection formatter, fixed-layout clipboard request, replacement
Kitty image, and 26 engine initialization rollback stages. Its test-enabled
build receipt is `22d604ac35f46613f6de8ffb1621725a2566ae74378a00d85c8aab4f45f9d4f1`.
The code and tooling validations included 197 contract checks and 42 archive
checks. The status report separately identifies the pinned VT library, the
latest stable VT tag and the Ghostty source version. The 20 status checks
passed, including network-free Locked, numeric version ordering, and missing or
moved tag fixtures. Online observed the same `vt-1.0.2` tag object and a newer
Ghostty development commit. A fresh signed-source x64 run passed both
`test-lib-vt` and `test-lib-vt-build` in Debug, with 114 build steps, 7,252
passing tests and 72 upstream skips. The header witnesses covered C11, C23
and C++17. The raw report is `.build/I59/native-x64-upstream/zig.stderr.log`.

#### Original x64 end-to-end speed gate

All corpora gathered 200 samples per metric. The paired validator matched
both behavior control digests and accepted VT ingest and snapshot latency.
Hosted render exceeded the original ceiling on both trials. The table shows
nearest-rank p95 in microseconds.

| Metric | Frozen incumbent | Original ceiling | 1.0.2 first | 1.0.2 repeat | Incumbent replay |
|---|---:|---:|---:|---:|---:|
| VT ingest | 892 | 982 | 876 | 844 | 1,514 |
| Snapshot | 3,619 | 3,981 | 3,625 | 3,687 | 5,506 |
| Hosted render | 6,798 | 7,478 | 30,709 | 30,882 | 30,835 |

The incumbent replay used the original retained build and runtime. Its hosted
render p95 was within 47 microseconds of the next 1.0.2 trial. A standalone hidden
960 by 640 Direct2D window measured 33.626 ms p95 inside `EndDraw` and 33.694 ms
after the package build completed. It measured 33.662 ms again after the
x64 Debug build, 34.209 ms after ARM64 package qualification, and 33.504 ms
after the native comparison passed. The probe ran on `DISPLAY1` at 120 Hz.
The original speed
gate remains open at 7,478
microseconds. The frozen snapshot median was 2,970 microseconds and the trial
medians were 3,294 and 3,325 microseconds. Kitty placement and pipeline
counters matched. The repeat reported 70,991,872 peak private bytes and
52,387,840 peak working-set bytes, compared with 71,098,368 and 52,379,648
for the frozen incumbent.

- [First candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_121913_i59-vt102-x64/results.json)
- [Incumbent replay](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_122227_i59-original-quiet/results.json)
- [Candidate repeat](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_122307_i59-vt102-x64-quiet/results.json)

Five further same-machine replays used the retained x64 Release receipts and
the original 7,478 µs hosted-render ceiling. The validator matched both control
digests and accepted VT ingest and snapshot latency in all five candidate
runs. Hosted-render p95 in microseconds was:

| Trial order | Incumbent replay | 1.0.2 | Original gate |
|---|---:|---:|---|
| Incumbent, candidate | 21,456 | 21,873 | Failed |
| Incumbent, candidate | 15,358 | 7,386 | Passed |
| Candidate, incumbent | 8,108 | 12,183 | Failed |
| Later incumbent, candidate | 8,218 | 13,472 | Failed |
| Later candidate, incumbent | 13,604 | 14,003 | Failed |

The passing run also recorded 947 µs VT ingest and 3,542 µs snapshot p95
against the original 982 µs and 3,981 µs ceilings. Its candidate receipt
and all required artifact hashes matched the previous trials. The repeat
failure left x64 hosted-render qualification open. The original p95 and
ceiling remain the admission comparison.

The console was unlocked on the same input desktop at 120 Hz. The standalone
hidden window's Direct2D `Flush` took 0.043 ms p95, and synchronized
`EndDraw` took about 33.6 ms. DXGI's vblank wait took 8.463 ms p95 and
`DwmFlush` took 8.900 ms p95. Software and unsynchronized diagnostic modes
ran faster. All evidence in the table used the original synchronized product
renderer, including the initial timing boundary and full corpus. The probe
logs are in `.build/I59/dwm-probe`.

The 18 further display-only probes measured synchronized `EndDraw` p95
between 9.876 ms and 26.127 ms. Offscreen Direct3D draws with verified readback
on the display's hardware adapter and a brief non-activating compositor
test did not restore a stable cadence. The x64 Product replays above retain
their original fixture and interpretation.


- Intermediate failure [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_153955_i59-incumbent-x64-idle-recheck/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_154001_i59-vt102-x64-idle-recheck/results.json).
- Passing trial [adjacent incumbent replay](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_154144_i59-incumbent-x64-cadence-recheck/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_154150_i59-vt102-x64-cadence-recheck/results.json).
- Reverse-order failure [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_154229_i59-vt102-x64-candidate-first/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_154235_i59-incumbent-x64-candidate-first/results.json).
- Later incumbent-first failure [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_161752_i59-incumbent-x64-quiet-final-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_161758_i59-vt102-x64-quiet-final-ab/results.json).
- Later candidate-first failure [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_161813_i59-vt102-x64-quiet-final-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_161819_i59-incumbent-x64-quiet-final-ba/results.json).

##### x64 rechecks on the merged source

The current-source test-enabled x64 Release build at `e3002c516` passed
all 177 Terminal self-tests. Receipt
`44c5de4a509173f0a02640eef606dc88f133b7364290d75b711b3e117d28abdc`
binds the rerun binaries. The Ghostty DLL bytes and Terminal DLL's
executable code match the previous 1.0.2 build. The test executable has
its own receipt identity.

All six candidate replays matched the PTY and snapshot controls and
reported 200 samples per metric. Both orders were exercised again after
recent input on the unlocked workstation. The results are p95 in
microseconds.

| Trial | Incumbent render | Candidate VT ingest | Candidate snapshot | Candidate render |
|---|---:|---:|---:|---:|
| Original ceiling | | 982 | 3,981 | 7,478 |
| Incumbent then candidate | 22,376 | 1,056 | 3,659 | 9,685 |
| Candidate then incumbent | 6,939 | 1,095 | 3,652 | 12,055 |
| Recent input, incumbent then candidate | 10,975 | 1,289 | 3,672 | 19,739 |
| Recent input, candidate then incumbent | 14,964 | 1,149 | 3,655 | 21,080 |
| Requested active session, incumbent then candidate | 10,240 | 972 | 3,483 | 11,242 |
| Requested active session, candidate then incumbent | 30,317 | 1,026 | 3,518 | 29,907 |

Hosted render exceeded its ceiling in all six trials. VT ingest passed
once during the requested workstation exercise.

After a user-triggered Windows graphics refresh, the unlocked workstation
still reported the 3840 × 2160 primary display at 120 Hz. Both original
comparisons matched the PTY and snapshot controls and collected 200 samples
per metric. The paired validator rejected both orders. Measurements are p95
in microseconds.

| Trial after refresh | Incumbent VT ingest | Incumbent render | Candidate VT ingest | Candidate snapshot | Candidate render |
|---|---:|---:|---:|---:|---:|
| Original ceiling | | | 982 | 3,981 | 7,478 |
| Incumbent then candidate | 1,150 | 8,781 | 1,204 | 3,913 | 12,453 |
| Candidate then incumbent | 954 | 10,561 | 1,130 | 3,846 | 9,673 |

Candidate render p50 was 5,043 and 4,879 µs. The frozen incumbent was
5,119 µs p50. A separate local x64 build ran from 17:23:21 to 17:28:00 UTC
and overlapped both post-refresh comparisons. A new pair in each order ran
after that build on the same unlocked 120 Hz desktop. The validator
accepted VT ingest, snapshot latency and both controls. Hosted render
exceeded the original 7,478 µs ceiling in both orders.

| Trial after local build | Incumbent render p95 (µs) | Candidate VT ingest p95 (µs) | Candidate snapshot p95 (µs) | Candidate render p95 (µs) |
|---|---:|---:|---:|---:|
| Incumbent then candidate | 31,319 | 789 | 3,437 | 31,507 |
| Candidate then incumbent | 31,412 | 927 | 3,520 | 31,119 |

A standalone hardware Direct2D probe also measured explicit synchronized
DXGI presents. All 200 calls succeeded in every run. The whole-frame p95
was 14.904 and 14.948 ms for the HWND swap chain and 8.510 and 14.097 ms
for composition. Direct2D draw preparation stayed below 0.310 ms p95.
These diagnostics use a simple surface in the same display session.

A CPU-only probe submitted the same four writes and two resizes to both
receipt-verified DLLs on x64. Each leg gathered 200 measurements and agreed
on the denied clipboard callback count and PTY reply byte count. In the first
order, VT write p95 was 516.2 µs for the incumbent and 564.3 µs for 1.0.2.
In reverse it was 511.6 µs for 1.0.2 and 522.2 µs for the incumbent.
The OSC 52 input alone varied between 467.1 and 758.1 µs p95 across the
four legs. The probe records thread cycles and wall time in
`.build/I59/vt-ingest-probe/20261205_172853-summary.csv`.
The original validator owns admission of the end-to-end Product.

- First merged trial [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_164801_i59-incumbent-x64-merged-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_164807_i59-vt102-x64-merged-ab/results.json).
- Reverse merged trial [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_164835_i59-vt102-x64-merged-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_164841_i59-incumbent-x64-merged-ba/results.json).
- Recent input [incumbent first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_165008_i59-incumbent-x64-active-merged-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_165014_i59-vt102-x64-active-merged-ab/results.json).
- Recent input [1.0.2 first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_165029_i59-vt102-x64-active-merged-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_165035_i59-incumbent-x64-active-merged-ba/results.json).

- Requested active session [incumbent first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_165349_i59-incumbent-x64-active-merged-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_165355_i59-vt102-x64-active-merged-ab/results.json).
- Requested active session [1.0.2 first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_165409_i59-vt102-x64-active-merged-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_165416_i59-incumbent-x64-active-merged-ba/results.json).

- Post-refresh [incumbent first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_172450_i59-incumbent-x64-refreshed-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_172455_i59-vt102-x64-refreshed-ab/results.json).
- Post-refresh [1.0.2 first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_172511_i59-vt102-x64-refreshed-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_172517_i59-incumbent-x64-refreshed-ba/results.json).
- After the local build [incumbent first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_212645_i59-incumbent-x64-quiet-after-h5-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_212659_i59-vt102-x64-quiet-after-h5-ab/results.json).
- After the local build [1.0.2 first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_212720_i59-vt102-x64-quiet-after-h5-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261205_212735_i59-incumbent-x64-quiet-after-h5-ba/results.json).

#### x64 portable package

The test-disabled Release build and clean-extraction smoke passed app startup
and the native Ghostty and Terminal contracts. The verified ZIP contains the
pinned DLL, its identity, and seven locked notices. Independent negative
checks rejected an incumbent DLL substitution and the retired Pixels notice.
The package SHA-256 is
`d78f5f2bde4c6885a220b364e1af55817ffc9aa596ec786a09ccf531f143926c`. The shipping
build receipt is `17a98bf8ecdcac5bf715dc055944843b081016bbea34b67bb74adce16b3cb484`.
The local package is `.build/AppPackages/RedSalamander-7.0.1-x64-Portable.zip`.

#### x64 runtime rollback

The mixed incumbent Terminal and 1.0.2 DLL exited with code 1 before writing
corpus evidence. The verified restore copied and hashed all 231 files in the
frozen Release tree. The restored incumbent exited with code 0 and reproduced
its original PTY output and snapshot digests. The rollback receipt is in
`.build/I59/x64-product-rollback-22d604ac35f4/rollback.json`.

#### Hosted native qualification

The exact runtime source checkpoint built an ARM64 Debug Product on the native
Arm64 OS and PowerShell process. The runtime and Terminal ABI self-tests
passed. The build receipt is
`b43a43981d6fb199a35579d11efbdd0166a1c8077480de89afa3494579e8d4bd`.
The upstream signed-source suite passed both build targets, with 58 build
steps, 7,252 tests passed and 72 upstream skips. Native Python verified all
217 ABI types against the Product DLL. That DLL has 209 exports and SHA-256
`2fd06d32d802a57bb11a703570c543a2e28ed3516d31f3f2c05523b4ec069579`.

The original hosted Commands run stopped before case launch. Its saved
foreground focus could not authorize the desktop boundary and restoration.
The product workflow now selects the same stock preparation and console-host
policy as the canonical native ARM64 Commands role. All 183 Release workflow
and hosted desktop fixture checks passed. The native ARM64 retry passed all
15 focused Commands cases in three filters with zero failures and skips.
The final workflow guard and all three archived case reports agreed. The
native Debug receipt was
`0c0988b73a345f07394d6caf8793c01ee0356e5dccac8bf2806099f4d774ad47`.
The same run passed clean-extraction smoke for the build 5 ARM64 Release ZIP.

The portable lane verified warm reuse and a byte-identical forced offline
rebuild of the ARM64 DLL. Its production Release and native clean-extraction
smoke passed. The archive and rollback details are recorded below.

The local x64 Debug Product also built without warnings. The local Commands
run recorded its foreground cases as pending. The Full Release suite owns
the broader runtime coverage for both architectures. P6 remains open until
native qualification and the original speed gate pass. P7 follows P6.

- [Native ARM64 ABI, Commands, and upstream suite](https://github.com/RedSalamanders/RedSalamander/actions/runs/47518551321)
- [Initial native ARM64 speed comparison and verified runtime rollback](https://github.com/RedSalamanders/RedSalamander/actions/runs/47521494248)
- [Native ARM64 comparison with one checkout](https://github.com/RedSalamanders/RedSalamander/actions/runs/47528189897)
- [Native ARM64 offline archive and portable ZIP qualification](https://github.com/RedSalamanders/RedSalamander/actions/runs/47523355419)
- [Native ARM64 Commands retry](https://github.com/RedSalamanders/RedSalamander/actions/runs/47534870782)
- [Full Release suite](https://github.com/RedSalamanders/RedSalamander/actions/runs/47518554385)

#### First native Full Release results

Both Release jobs at `98ef8c72a1b5095afc54995d6ead071b93a7324a` completed
with failures. Each job reported eight tooling witnesses, ten Commands
cases, one File Operations case and one crash harness failure. The artifacts
retain each complete suite report and its per-case evidence.

| Architecture | Passed | Failed | Skipped |
| --- | ---: | ---: | ---: |
| x64 | 3,102 | 20 | 77 |
| ARM64 | 3,103 | 20 | 76 |

The ARM64 Full failure came from the earlier source. The targeted native
ARM64 Commands retry passed all 15 Terminal cases on its recorded source.

The Terminal runtime dependency witness now expects the two runtime files
and seven shipped notices. All 48 build reproducibility checks passed
locally. The previously missing tooling inventory registrations and root
command map were corrected on this branch. I59 incorporates main's reviewed
fixes for the inherited crash isolation, File Operations, plugin refresh,
device recovery and UI Automation failures at `ed086422c`. Another 282
tooling and source-contract checks passed on that merged revision. Both
updated Full Release jobs started on the same commit on 2026-12-05.

The preceding main Release regression at `ab2273cf8` reported one x64
failure and two ARM64 failures. Both jobs failed
`FileOps_ReviewRemediationContracts`. The ARM64 trace reports correct file
outputs, skip and replacement totals, with the overlap credited to a
different contextual replacement rule. ARM64 also reported incomplete
Commands case coverage, classified as flaky by the runner.
[Main Release regression](https://github.com/RedSalamanders/RedSalamander/actions/runs/47526627817)

A focused, non-activating x64 Release run on I59 source `59ce40268` passed
`FileOps_ReviewRemediationContracts` and its setup and cleanup. The trace
credited two replacements to each rule in the overlap scenario. The
test-enabled build receipt is
`ef4e9ff142c33502fcb80add71dbd5d08470eb2281368b49cb4a31fefc8398ea`.
The focused runner returned exit 2 with a repository verdict of
`NOT_EVALUATED` and reported 13 sandbox entries outside the focused run.
The run ID is `20261205T213416Z-63964-e4c420beaabe4caa8af3d24742f52813` and the
console log is `.build/I59/fileops-review-local-20261205_213413.txt`.

- [First x64 Full job and evidence](https://github.com/RedSalamanders/RedSalamander/actions/runs/47518554385/job/145669525814)
- [First ARM64 Full job and evidence](https://github.com/RedSalamanders/RedSalamander/actions/runs/47518554385/job/145669525506)
- [Full Release on the updated branch](https://github.com/RedSalamanders/RedSalamander/actions/runs/47543226310)
- [Main qualification fixes](https://github.com/RedSalamanders/RedSalamander/pull/510)
- [Main Move and UIA follow-up](https://github.com/RedSalamanders/RedSalamander/pull/511)


#### ARM64 portable package

The test-disabled native Release ZIP passed clean-extraction app startup and
all built-in plugin contracts. Direct inspection matched the Terminal DLL,
VT runtime, identity and seven notices against the Release receipt and
bound the runtime bytes to the cache reuse and forced offline proof.
`RedSalamander-7.0.4-ARM64-Portable.zip` has SHA-256
`c4e42efbf9745f805e0cbb9bdbd076ad975cfee2b4d19380ba191e1faa4f02bb`.
Its build receipt is
`e69b8023e3a2db22df5b68deeded42192a4a8141fb9d87d5e9cd26c36e3e05d5`.
The local verification record is
`.build/I59/hosted/47523355419/portable-verified.json`.
The x64 and ARM64 qualification ZIPs used separately dispatched build numbers
1 and 4.

The repeat native ARM64 package run on
`e21f71ea491ffb53ed2e38ca1fdcd1bdc929db18` passed initial build, warm
reuse, byte-identical forced offline rebuild, Release build and
clean-extraction startup and plugin smoke. The native Zig allocator
witness passed with 58 build steps and 69 tests. Its artifact passed
SHA-256 verification against GitHub and bound the witness to the same
1.0.2 runtime DLL. The archive inspection matched the seven notices,
paired Terminal DLL and runtime bytes to the Release build receipt.
`RedSalamander-7.0.6-ARM64-Portable.zip` has SHA-256
`902291227ec6775b3e6d5e070804f6dcff1abbfef92f47476c943348e3a3c79f`
and receipt
`7a8f2c98a5848660e3d61a289ad013055ebd9f6321112784775c5fb94460e5cd`.
The verified package and report are in
`.build/I59/hosted/47720532782/`.
[Native ARM64 archive, allocator and ZIP checks](https://github.com/RedSalamanders/RedSalamander/actions/runs/47720532782/job/146306927882)

#### Original native ARM64 end-to-end speed gate

The first pair used the frozen incumbent source and the 1.0.2 candidate on
native ARM64 runner `2b33e064be99`. Each metric has 200 raw samples. Both PTY
and snapshot controls matched. The validated archives report these nearest-rank
p95 values in microseconds.

| Metric | Incumbent | Ceiling | 1.0.2 |
|---|---:|---:|---:|
| VT ingest | 861 | 948 | 903 |
| Snapshot | 3,965 | 4,362 | 4,097 |
| Hosted render | 3,778 | 4,156 | 3,883 |

The paired validator rejected the evidence because the two receipt identities
bound different physical checkouts. These measurements are retained as
diagnostics.

- [Initial incumbent archive](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261205_135625_i59-incumbent-arm64/results.json)
- [Initial 1.0.2 archive](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261205_135645_i59-vt102-arm64/results.json)

The corrected comparison built the frozen source and candidate from one
physical checkout with the same pinned dependencies. The native validator
accepted both exact receipts, the PTY and snapshot controls, and all three
metrics from 200 raw samples per side. Local verification of the downloaded
binaries, manifests, receipts and samples reproduced the p95 values.

| Metric | Incumbent | Ceiling | 1.0.2 |
|---|---:|---:|---:|
| VT ingest | 753 | 829 | 810 |
| Snapshot | 3,949 | 4,344 | 4,079 |
| Hosted render | 3,489 | 3,838 | 3,491 |

The corrected candidate values also fall within the first attempt's recorded
ceilings. The existing x64 original speed gate remains open.

- [Accepted incumbent archive](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261205_144606_i59-incumbent-arm64/results.json)
- [Accepted 1.0.2 archive](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261205_150302_i59-vt102-arm64/results.json)

#### Native ARM64 runtime rollback

The mixed incumbent Terminal and 1.0.2 DLL exited with code 1 before writing
corpus evidence. The verified restore copied and hashed all 231 files and
reproduced the frozen incumbent's original PTY and snapshot controls with exit
code 0. Both native runs verified the rollback. The corrected run's rollback
receipt binds the accepted native incumbent build and is in the hosted
comparison artifact.

#### DxUi API 4 hosting prototype

An isolated native x64 prototype used the pinned DxUi API 4 library at
`7fb2ab71852087d93b3a3e5b3ba504c37f56267c`. Both hidden Terminal window
hierarchies attached a WARP child in HWND and composition swap-chain modes.
Each case prepared a frame, resized at 96 DPI, applied a test theme, exposed
a named button and its Invoke pattern through UI Automation, routed one
synthetic Enter, and detached on `WM_NCDESTROY` without taking focus.
The source and log are under `.build/I59/dxui-api4-host-probe/`.
Production question routing, live focus, DPI transitions and theme coverage
remain P7/P8 work.


### Resume after the workstation shutdown on 2026-12-05

The local test processes finished before shutdown. The branch carries the
validated raw data for 38 VT archives. The two jobs of the updated
Full Release run were executing on the merged runtime checkpoint
`ed086422c4a74e60e497ae57588b29df48ea9ba4`. Read their final suite reports
when the workstation is back. [x64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/47543226310/job/145746044761) · [ARM64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/47543226310/job/145746045183)

The local `.build/I59` packet contains the exact frozen x64 builds, the
runtime rollback manifest, the original comparison script, the signed
archive verification, and the saved native ARM64 artifacts. Preserve it
until both checkpoints and their rollback proofs are complete.

Use this worktree for the first x64 check after sign-in. Verify the same
unlocked console display at 120 Hz and allow local native builds to finish.
The script verifies the two immutable Release receipts and checks the
original corpus, controls, 200 samples per metric, and frozen ceilings.

```powershell
pwsh -NoProfile -File ./.build/I59/Measure-FrozenX64Pair.ps1 -MergedStage -Tag after-shutdown-ab
pwsh -NoProfile -File ./.build/I59/Measure-FrozenX64Pair.ps1 -MergedStage -Tag after-shutdown-ba -CandidateFirst
```

Archive both orders. The last quiet candidate runs passed VT ingest and
snapshot and reached 31.507 and 31.119 ms render p95 against the original
7.478 ms ceiling. Runtime admission requires the original speed gate and
the native Full Release checks. Production DxUi questions follow that
admission.

### Workstation return and Full Release results on 2026-12-06

#### x64 Full Release

The native x64 Full Release job passed at `ed086422c4a74e60e497ae57588b29df48ea9ba4`.
The report recorded 3,130 passes, zero failures, 73 skips and a clean
sandbox audit. [x64 Full Release result](https://github.com/RedSalamanders/RedSalamander/actions/runs/47543226310/job/145746044761)

#### ARM64 Full Release

The native ARM64 Full Release job on the same source recorded 3,129
passes, one failure, 73 skips and a clean sandbox audit. The sole failing
case was `settings_save_queue_serializes_coalesces_and_flushes`. Its ordering
child passed its assertions and logged message-loop exit `0` and the start
of result archiving. The child process then exited with `0xC0000005`. The
trace reaches finalization and the faulting frame remains unknown.
[ARM64 Full Release result](https://github.com/RedSalamanders/RedSalamander/actions/runs/47543226310/job/145746045183)

Six isolated non-activating x64 Release runs of the ordering child passed
the case and exited zero. They used the retained test-enabled receipt
`ef4e9ff142c33502fcb80add71dbd5d08470eb2281368b49cb4a31fefc8398ea`.
The native ARM64 job was retried on the original source as attempt 2, using
the successful x64 result from attempt 1.
[ARM64 Full Release retry](https://github.com/RedSalamanders/RedSalamander/actions/runs/47543226310/job/146074668528)

Attempt 2 stopped before Commands launched. The host closed the approved
Microsoft Account prompt, then failed to capture a foreground identity on
the next observation. The interrupted run has no Full Release verdict.
Its evidence artifact is `15992451005` with SHA-256
`9134cbd4d70b040f76108d7d23ce06c79b96725c634139716e2cb72d3958d0ad`.
The hosted ARM64 fixture now takes one fresh capture after this transition.
The retry uses the full desktop and identity checks and fails if the
identity remains unavailable. The Settings ordering case from attempt 1
still needs a native Full Release result.
[Hosted desktop fixture](../../../Tools/Modules/Testing/HostedTestDesktop.psm1)

#### Original x64 speed gate after shutdown

The workstation showed a new Windows boot and the same unlocked 120 Hz
console display. Both orders matched the retained binary receipts, PTY
and snapshot controls, and gathered 200 samples per metric. The original
validator rejected both candidate runs. Durations are p95 in microseconds.

| Trial | Incumbent VT ingest | Incumbent render | Candidate VT ingest | Candidate snapshot | Candidate render |
| --- | ---: | ---: | ---: | ---: | ---: |
| Original ceiling | | | 982 | 3,981 | 7,478 |
| Incumbent then candidate | 1,037 | 29,814 | 1,034 | 3,707 | 30,617 |
| Candidate then incumbent | 1,040 | 30,296 | 978 | 3,732 | 30,219 |

- Incumbent first [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_115850_i59-incumbent-x64-after-shutdown-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_115859_i59-vt102-x64-after-shutdown-ab/results.json).
- Candidate first [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_115921_i59-vt102-x64-after-shutdown-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_115930_i59-incumbent-x64-after-shutdown-ba/results.json).

The original x64 speed gate and ARM64 Full Release are open. Runtime
admission precedes the production DxUi questions.

#### Synchronized x64 presentation trace and repeat on 2026-12-06

The same retained Product receipts ran on the unlocked, fixed-refresh
120 Hz x64 console. The primary and secondary display paths reported
physical and virtual refresh rates of 120 Hz and 60 Hz respectively, with
dynamic refresh disabled for both. The untraced pairs used the original
corpus, hidden HWND, synchronized renderer, sample counts and validator.
Both digests without the named delta matched. Durations are p95 in
microseconds.

| Untraced order | Incumbent render | Candidate VT ingest | Candidate snapshot | Candidate render | Gate |
| --- | ---: | ---: | ---: | ---: | --- |
| Original ceiling | | 982 | 3,981 | 7,478 | |
| First incumbent-first pair | 6,929 | 1,173 | 3,605 | 6,928 | VT ingest failed |
| First candidate-first pair | 7,305 | 977 | 3,526 | 6,729 | Passed |
| Confirmation incumbent-first pair | 31,739 | 914 | 3,155 | 8,532 | Hosted render failed |
| Confirmation candidate-first pair | 9,128 | 980 | 3,245 | 9,116 | Hosted render failed |

- First [incumbent-first incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_214149_i59-incumbent-x64-trace-free-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_214155_i59-vt102-x64-trace-free-ab/results.json).
- First [candidate-first 1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_214211_i59-vt102-x64-trace-free-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_214216_i59-incumbent-x64-trace-free-ba/results.json).
- Confirmation [incumbent-first incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_214956_i59-incumbent-x64-quiet-confirm-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_215009_i59-vt102-x64-quiet-confirm-ab/results.json).
- Confirmation [candidate-first 1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_215023_i59-vt102-x64-quiet-confirm-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_215029_i59-incumbent-x64-quiet-confirm-ba/results.json).

ETW matched the 200 timed frames to their actual DXGI Present calls
within the Direct2D paint. Both builds issued `Present(1, 0)` and all
observed calls returned success. The slow trace put 36.110 ms incumbent
and 13.561 ms candidate p95 inside Present. The corresponding whole frames
were 37.246 and 14.515 ms. The remainder of each sampled frame was at
most 1.394 ms p95. The traces establish the location of the shared delay
inside synchronized presentation. Its host or driver trigger remains
unconfirmed. The traced runs serve as diagnostics.

- First trace [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_214120_i59-incumbent-x64-present-etw-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_214126_i59-vt102-x64-present-etw-ab/results.json).
- Slow trace [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_215056_i59-incumbent-x64-full-present-trace/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_215103_i59-vt102-x64-full-present-trace/results.json).

#### x64 display isolation and restored original gate

The user temporarily disconnected the 60 Hz display. With one fixed 120 Hz
output, the standalone synchronized Direct2D probe reached 33.444 ms p95
inside `EndDraw`. The two Product builds still showed 30.473 ms incumbent
and 52.508 ms candidate hosted-render p95. This diagnostic establishes
that the secondary display is unnecessary to reproduce the stall.
[Single-display incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_215810_i59-incumbent-x64-solo-display-diag/results.json)
and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_215822_i59-vt102-x64-solo-display-diag/results.json).

The user restored both fixed-refresh displays. The original validator
rejected both orders using the retained receipts and all 200 samples.
Durations are p95 in microseconds.

| Restored order | Incumbent render | Candidate VT ingest | Candidate snapshot | Candidate render |
| --- | ---: | ---: | ---: | ---: |
| Original ceiling | | 982 | 3,981 | 7,478 |
| Incumbent first | 30,544 | 960 | 3,823 | 31,229 |
| Candidate first | 10,699 | 1,053 | 3,887 | 30,814 |

- [Incumbent-first incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_220043_i59-incumbent-x64-restored-display-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_220054_i59-vt102-x64-restored-display-ab/results.json).
- [Candidate-first 1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_220119_i59-vt102-x64-restored-display-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_220129_i59-incumbent-x64-restored-display-ba/results.json).

The NVIDIA 617.14 driver logged timeout recovery shortly after boot. The
reset events predate the timed stalls. The 120 Hz kernel v-blank events
in the slow trace had a maximum interval of 8.562 ms, while a single
synchronized Present exceeded 44 ms. The workstation display path
remains the focus of the diagnosis.

The owner selected the installed NVIDIA 617.14 driver for further tests.
The installed GIGABYTE graphics module reports `25.12.12.01`. During a
standalone probe, its FrameView helper consumed approximately one CPU core
and its `Gv_PresentMon` capture collected DXGI and compositor events.
The user exited the Control Center UI. Its background helpers and trace
survived, and Windows returned access denied when the diagnostic attempted
to stop that trace. A comparison with the collector retired is pending.
[GIGABYTE package listing](https://www.gigabyte.com/Support/Utility/Vga-Utility)
and [reported GIGABYTE stutter](https://www.techradar.com/computing/gpu/annoyed-by-stuttering-in-your-pc-games-of-late-if-youve-got-an-nvidia-gpu-and-run-the-gigabyte-control-center-you-need-to-update-the-app).

The original x64 gate was repeated while Control Center's UI was closed
and its FPS capture was still active. The incumbent-first candidate
rendered at 6,526 µs p95 and exceeded the ingest ceiling at 1,081 µs.
The candidate-first run passed ingest at 974 µs and exceeded the render
ceiling at 30,069 µs. Its adjacent incumbent rendered at 31,973 µs p95.
The quiet repeat left the x64 gate open.

- [Incumbent-first incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_222843_i59-incumbent-x64-gcc-ui-closed-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_222849_i59-vt102-x64-gcc-ui-closed-ab/results.json).
- [Candidate-first 1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_222905_i59-vt102-x64-gcc-ui-closed-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_222914_i59-incumbent-x64-gcc-ui-closed-ba/results.json).

The orphaned FrameView helper subsequently exited after a targeted stop.
Its separate FPS trace was still active. The standalone Direct2D probe
reached 33.861 ms p95. The original validator rejected both Product
orders on VT ingest and hosted render. Candidate render p95 was
29.796 ms incumbent-first and 17.026 ms candidate-first. Adjacent
incumbent values were 30.635 and 17.689 ms. Windows denied ordinary
console access to the remaining capture process, so the trace-off
comparison still awaits an authorized way to retire that capture.

- [Incumbent-first incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_224443_i59-incumbent-x64-frameview-off-ab/results.json) and [1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_224456_i59-vt102-x64-frameview-off-ab/results.json).
- [Candidate-first 1.0.2](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_224515_i59-vt102-x64-frameview-off-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_224523_i59-incumbent-x64-frameview-off-ba/results.json).

#### Synchronized x64 flip-presentation and clipboard-denial probes

The one-buffer legacy synchronized path reproduced the delay on the RTX
5080 with driver 617.14 and both displays restored. With explicit nominal
swap-chain refresh rates of 60 Hz and 120 Hz, the standalone frame p95
ranged from 30.061 to 32.946 ms. A two-buffer hardware `FLIP_DISCARD` path
reduced it to 8.445 and 8.461 ms under continuous submission and 4.844 ms
in both paced trials. All measured presentations succeeded.

The test-enabled Terminal build at
`959b6082816fa87c079d826d5c150c83bdfabf83` uses that synchronized flip
path. It runs the original hidden HWND workload and measures a completed
draw and `Present(1, 0)` inside the original frame timing boundary. ETW
matched all 200 timed frames to successful Present calls for each leg.
Incumbent frame and Present p95 were 13.490 and 12.368 ms. Flip frame and
Present p95 were 4.794 and 3.972 ms. The raw Present events and standalone
probe logs are retained in `.build/I59/dwm-probe`.

The flip-only build passed 177 Terminal self-tests and met the snapshot
and hosted-render ceilings in both untraced orders. VT ingest still
exceeded its ceiling in both orders. A companion 1.0.2 engine-only probe
isolated part of that cost to decoding already-denied OSC 52 writes.
Omitting the write callback under Deny reduced corpus VT ingest p95 from
511.9 to 317.2 µs and from 485.0 to 294.0 µs across the two orders.
The PTY output was identical. Raw samples and thread cycles are in
`.build/I59/vt-ingest-probe`.

The combined build at `8fabab1aa6172a257b7afb5c35d32837ed05a011`
clears the engine's clipboard-write effect under Deny and uses the
callback for Ask and Allow. The corpus applies Deny through the regular
policy setter during untimed setup. The runtime DLL and workload are
identical across the two diagnostic builds. The combined build passed
180 Terminal self-tests including live Deny and callback restoration
on Allow. Its test-enabled Release receipt is
`876e46807223871ef92c95aa8d581c6c8a7ace7ae84357c106e6938ba76d146f`.

Each leg retained 200 samples per metric and matched the original PTY
and snapshot control digests. The table gives candidate p95 in µs.

| Candidate | Order | VT ingest | Snapshot | Hosted render | Original validator |
|---|---|---:|---:|---:|---|
| Original ceiling | | 982 | 3,981 | 7,478 | |
| Flip only | Incumbent first | 1,086 | 3,838 | 5,231 | VT ingest failed |
| Flip only | Candidate first | 1,044 | 3,893 | 5,313 | VT ingest failed |
| Flip and Deny | Incumbent first | 756 | 3,681 | 5,445 | Passed |
| Flip and Deny | Candidate first | 659 | 3,702 | 5,399 | Passed |

All ten run archives passed individual validation. The combined build
passes the original numeric ceilings, corpus controls and receipt checks
in both orders. Its renderer is confined to the diagnostic branch
`ej/i59-synchronized-flip-probe`. Section 8.4 applies to the production
implementation of the approved renderer. Qualify the exact Release
profiles, packages and rollback on both architectures.

- Flip only, incumbent first. [Incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_231837_i59-incumbent-x64-flip-probe-ab/results.json) and [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_231846_i59-vt102-x64-flip-probe-ab/results.json).
- Flip only, candidate first. [Candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_231916_i59-vt102-x64-flip-probe-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_231921_i59-incumbent-x64-flip-probe-ba/results.json).
- ETW pair. [Incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_232033_i59-incumbent-x64-flip-probe-etw/results.json) and [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_232040_i59-vt102-x64-flip-probe-etw/results.json).
- Flip and Deny, incumbent first. [Incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_233610_i59-incumbent-x64-flip-deny-ab/results.json) and [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_233625_i59-vt102-x64-flip-deny-ab/results.json).
- Flip and Deny, candidate first. [Candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_233652_i59-vt102-x64-flip-deny-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_233657_i59-incumbent-x64-flip-deny-ba/results.json).

#### Clipboard denial with the original x64 renderer

A separate Release diagnostic applied only the clipboard-denial change at
`ae356384f4856bbc7f0f67385a7d812de4c6a0a1`. Its Terminal renderer source
matches the 1.0.2 Product candidate. The runs used the same runtime DLL,
original corpus, and original reference ceilings. All 180
Terminal self-tests and four archive checks passed. The test-enabled
Release receipt is
`274c8d183df200cdf6d73e65e514f16d46adba185b59ea1a2cda4ed54c5ce548`.
Durations are p95 in µs.

| Order | Incumbent render | Candidate VT ingest | Candidate snapshot | Candidate render |
|---|---:|---:|---:|---:|
| Original ceiling | | 982 | 3,981 | 7,478 |
| Incumbent first | 30,572 | 633 | 3,784 | 30,753 |
| Candidate first | 29,825 | 694 | 3,798 | 9,161 |

Both orders matched the original control digests and met the VT and
snapshot ceilings. The original validator rejected both on hosted
render. The measurements isolate the remaining x64 blocker to the
legacy synchronized presentation path. The same-renderer speed gate in
section 8.4 remains open.

- Incumbent first. [Incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_235323_i59-incumbent-x64-legacy-deny-ab/results.json) and [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_235336_i59-vt102-x64-legacy-deny-ab/results.json).
- Candidate first. [Candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_235436_i59-vt102-x64-legacy-deny-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261206_235442_i59-incumbent-x64-legacy-deny-ba/results.json).

#### ARM64 Full Release after the fixture fix

The desktop and source-contract suites passed 390 local cases after the
fixture correction. Native Full Release at
`6f12db060acaae6348470569c33c6bafd70244f1` reached the protected Commands
desktop and completed with 3,130 passes, one failure and 73 skips. The
previously failing Settings save ordering case passed. The reported
validation-acceptance failure reflects the same single Archive
Commands failure.
[Native ARM64 Full Release attempt 1](https://github.com/RedSalamanders/RedSalamander/actions/runs/47706261232/job/146261454014)

The `7z-exact` branch of
`cmd_pane_archive_pack_unpack_zip_roundtrip_and_validation` published
the expected five entries and mounted the expected archive. The
registered provider returned `0x80070002` for two root reads, and the
pane timed out waiting for `tree` and `peer.txt`. The saved 7z listed all
five entries and contained the approved nested payload. The receipt-verified
x64 7z provider independently listed the two root items and read the
approved payload before and after a ZIP mount. The same Archive case
passed in the prior native ARM64 Full Release attempt.

The native artifact matched GitHub's SHA-256. The original log, Commands
trace, perf metrics, and exact archives are retained under
`.build/I59/hosted/47706261232/`. Attempt 2 repeated the same source and
Full Release profile with the original assertions and timeouts. It passed
with 3,131 passes, zero failures, and 73 skips. The archived Commands trace
records a pass for the Archive case. The separate attempt 2 ZIP matched
GitHub SHA-256 `52a9328cd1e158391051629da9856b32f0c1672abe763795ae300592afcd1ded`.
This closes the retry of the pre-flip checkpoint. The production renderer
has its own native Full Release results.
[Native ARM64 Full Release attempt 2](https://github.com/RedSalamanders/RedSalamander/actions/runs/47706261232/job/146364435378)

#### First production flip measurements on x64

Test-enabled Release at `927dd6371970d2f7f98d99170b08d464fbad5dce`
used synchronized hardware flip with driver 617.14 and the 120/60 Hz
display configuration. All four corpora matched the frozen behavior
controls and recorded 200 samples per metric. The WARP lifecycle witness
in the Terminal self-tests failed and the subsequent pairs are diagnostic.

| Trial order | VT ingest p95 | Snapshot p95 | Hosted render p95 |
|---|---:|---:|---:|
| Original ceilings | 982 µs | 3,981 µs | 7,478 µs |
| Incumbent first | 920 µs | 13,983 µs | 11,021 µs |
| Candidate first | 801 µs | 3,916 µs | 9,326 µs |

During a second quiet window the retained flip prototype reached
9,209 µs p95. Its timed `Present(1, 0)` calls reached 8,082 µs p95.
The production candidate reached 5,443 µs p95 in the same window and
passed all three original limits. Its Present calls reached 4,629 µs p95.
All 200 timed Present calls succeeded in each build. Incumbent frame
p95 was 28,677 µs and 17,245 µs in the two pairs. The prototype also
reproduced the variable synchronized Present delay. The DXGI trace is
`.build/I59/dwm-probe/prototype-production-20261207_070026.etl`.

A standalone WARP probe on the same host presented successfully through
hardware and WARP, with zero-size suspension and a 421 × 301 restore.
The Product witness now uses its own hidden HWND and records the failing
stage and HRESULT. The speed gate still requires the fully passing
Production build in both orders.

- [First candidate pair](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_065554_i59-vt102-x64-warpdiag-ab/results.json) and [reverse candidate pair](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_065708_i59-vt102-x64-warpdiag-ba/results.json).
- [Traced prototype](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_070029_i59-vt102-x64-warp-prototype/results.json) and [traced production candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_070126_i59-vt102-x64-warp-product/results.json).

#### x64 qualification of synchronized flip

Test-enabled Release at `af61a124112ad2dbcf2640e5eab64bf2df32b85f`
passed all 181 Terminal self-tests, including the isolated WARP lifecycle.
The pair at receipt `ee2d3734cc49e3ba9ff7baeda588a38f5c5d8ddb68a798845222b0c75fc1cf46`
met the original limits in both orders. The native x64 console used driver
617.14 and the 120/60 Hz display configuration throughout the repeat.
Each corpus retained 200 samples per metric and matched the original
PTY and snapshot controls. The candidate trace recorded synchronized flip.

| Metric | Frozen p95 | Original ceiling | Incumbent first | Candidate first |
|---|---:|---:|---:|---:|
| VT ingest | 892 µs | 982 µs | 757 µs | 757 µs |
| Snapshot | 3,619 µs | 3,981 µs | 3,836 µs | 3,822 µs |
| Hosted render | 6,798 µs | 7,478 µs | 5,284 µs | 5,276 µs |

The incumbent replays reached 13,703 µs and 22,865 µs hosted-render p95.
The admitting comparisons used the original frozen samples. An earlier
pair on the same candidate passed render in both orders and failed the
candidate-first snapshot limit at 4,435 µs. Its archives are retained.

- Incumbent first [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_072241_i59-incumbent-x64-flip-qual2-ab/results.json) and [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_072247_i59-vt102-x64-flip-qual2-ab/results.json).
- Candidate first [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_072318_i59-vt102-x64-flip-qual2-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_072324_i59-incumbent-x64-flip-qual2-ba/results.json).
- Earlier [incumbent-first candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_072021_i59-vt102-x64-flip-qual1-ab/results.json) and [candidate-first candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_072051_i59-vt102-x64-flip-qual1-ba/results.json).

The exact-source x64 rollback rejected the mixed DLL pair, restored the
231-file incumbent Release closure byte-for-byte, and reproduced the
original PTY and snapshot digests. The preserved staged report is
`.build/I59/x64-product-rollback-ee2d3734cc49/rollback.json`.

Warm cache reuse and a forced offline rebuild reproduced the original
VT 1.0.2 DLL bytes. The test-disabled Release ZIP booted from a clean
extraction and passed the built-in plugin contracts. ZIP inspection matched
`Terminal.dll`, `ghostty-vt.dll`, the runtime identity and seven notices
to receipt `d71ae773c42660005293794c001808915c6f9a5a7459d8b4e5cba9fd6e5d7150`.
`RedSalamander-7.0.7-x64-Portable.zip` has SHA-256
`dd721a7fb0795f848fd230ac3cd11d397a5aa1b62f806f6fc2874f18e8167ba6`.
Proof and receipt copies are in `.build/I59/x64-flip-portable-af61a1241/`.

A native MSVC C witness used the same DLL and headers. A skin-tone sequence
on a text-default base occupied two cells in mode 2027. OSC 72 emitted no
reply and left the cursor intact, and the following cursor-status query
received its expected PTY reply. The witness lives under `.build/I59/dwm-probe/`.
The separate x64 MSVC typed-batch witness returned `GHOSTTY_INVALID_VALUE`
on the middle selector, reported one initialized output, and left the final
output untouched. It also read the exact three expected RGB bytes. Its result
is `.build/I59/dwm-probe/vt-typed-batch-af61a1241.txt`. The Terminal self-tests
exercise the real capture and conversion pipeline, including the first
chunk's visible fallback, exact replacement pixels, promotion, and the old
generation's retirement.

Native Full Release qualification for this source continues.
[Native Full Release x64 and ARM64](https://github.com/RedSalamanders/RedSalamander/actions/runs/47771186396)

#### Native ARM64 synchronized flip comparison

The ARM64 Product job on `af61a124112ad2dbcf2640e5eab64bf2df32b85f`
recorded synchronized flip on the Cobalt 200 runner. The fresh pair shared
the corpus, 200 samples per metric, and the original PTY and snapshot
digests. The synchronized flip candidate exceeded both hosted-render
ceilings. The independently frozen ceiling remains 3,838 µs.

| Metric | Fresh incumbent p95 | Original ceiling | Candidate p95 |
|---|---:|---:|---:|
| VT ingest | 541 µs | 829 µs | 309 µs |
| Snapshot | 2,974 µs | 4,344 µs | 3,058 µs |
| Hosted render | 3,122 µs | 3,838 µs | 28,362 µs |

Both archive layouts passed local verification.
[Fresh incumbent](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_081233_i59-incumbent-arm64/results.json)
[Synchronized flip candidate](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_082355_i59-vt102-arm64/results.json)

The required native Commands retry passed 15 cases with zero failures
and skips. Runtime rollback rejected the mixed pair, restored 231 files,
and matched the original PTY and snapshot digests. The test-disabled
ARM64 portable 7.0.7 ZIP passed clean-extraction startup and built-in plugin
checks. Independent inspection matched the Terminal DLL, runtime, exact
release identity, and seven notices to Release receipt
`ddf7be7c1c39137f18770af79160045f212c7dbf7df8b2c19608035923e2f468`.
The portable ZIP SHA-256 is
`caee5414e432b55370ea06fbad21d7e7573437fb49ed351e6fffb2f18e378342`.
The native runtime hash matches the earlier forced offline witness.

The native Zig run completed all 58 steps with 7,254 passing tests and
72 upstream skips. The allocator observed six growths and 22,808 retained
bytes. The ABI schema verifier failed before launch because Python
resolution returned both the hosted native executable and the Windows
application alias. The next Product job selects one executable from PATH
and checks its native architecture before validating the schema. It also
produces the forced offline archive receipt in the same admitting run.
The SHA-verified Product and Commands artifacts are preserved under
`.build/I59/hosted/47771186132/`.
[Native ARM64 Product](https://github.com/RedSalamanders/RedSalamander/actions/runs/47771186132/job/146469878763)

An isolated native ARM64 probe identified the Hyper-V display's Microsoft
Basic Render Driver (`0x1414:0x008c`) as the adapter behind the attached
output. Its DXGI software flag was clear. Two orders of five warmups and
200 samples produced synchronized Present p95 of 16.09 and 16.07 ms. The
same swap-chain setup with `Present(0, 0)` produced 0.13 and 0.12 ms Present
p95. The legacy HWND frame p95 was 0.19 ms in that probe. This isolates the
display wait independently of Terminal parsing and text rendering.
[Native display diagnostic](https://github.com/RedSalamanders/RedSalamander/actions/runs/47786115270/job/146516640662)
[Microsoft Basic Render adapter enumeration](https://learn.microsoft.com/windows/win32/direct3ddxgi/d3d10-graphics-programming-guide-dxgi#new-info-about-enumerating-adapters-for-windows-8)

The first correction selected immediate flip for that adapter and
synchronized flip on hardware adapters. That source, `f4ef80fa3`, entered
native Product and Full Release qualification. The test trace records the
effective mode for each corpus.

#### x64 replay after the workstation restart

The local Windows build's servicing revision changed from `9974` to
`10075`, and the RTX 5080 reported driver `32.0.16.2147` (621.47).
The fresh incumbent and candidate in every pair shared the observed
Windows revision, driver, 120/60 Hz display configuration, and compiler and
dependency identities. The frozen archive remains the ceiling reference.

Synchronized flip on `f4ef80fa3` recorded 11,330 µs render p95
incumbent-first and 7,327 µs candidate-first. A standalone RTX 5080
flip probe measured 8.29 and 8.32 ms p95 inside synchronized Present
alone. The same probe measured 6.19 and 0.04 ms with immediate flip,
including repeat evidence for the display scheduler's variation.
[Synchronized incumbent-first candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_093301_i59-vt102-x64-flip-osrev8e-ab/results.json)
[Synchronized candidate-first candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_093335_i59-vt102-x64-flip-osrev8e-ba/results.json)

The test-enabled Release immediate-flip exercise on `69765d701`
passed both orders with unchanged behavior digests and 200 samples per
metric. Each leg had a 15-second quiet settle before the existing
warmups. The observer counted zero compiler records across the four
measured legs. Both fresh same-revision comparisons passed, and both
candidate runs passed the original numerical ceilings. The local process
observer report `.build/I59/dwm-probe/flip-osrev0u-load.jsonl` has SHA-256
`5a87ebb7928263aeaea2f7549010b45e1b693c6a0554362866a6e3cf9e218205`.

| Metric | Original ceiling | Incumbent first | Candidate first |
|---|---:|---:|---:|
| VT ingest | 982 µs | 604 µs | 466 µs |
| Snapshot | 3,981 µs | 2,966 µs | 2,873 µs |
| Hosted render | 7,478 µs | 814 µs | 640 µs |

- Incumbent first [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_102056_i59-incumbent-x64-flip-osrev0u-ab/results.json) and [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_102120_i59-vt102-x64-flip-osrev0u-ab/results.json).
- Candidate first [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_102240_i59-vt102-x64-flip-osrev0u-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_102258_i59-incumbent-x64-flip-osrev0u-ba/results.json).
- The earlier monitored immediate-flip candidate reached 7,774 µs in
  incumbent-first order. A later repeat overlapped an unrelated
  compilation. Its process observer recorded 1,010 compiler appearances
  in 40 snapshots for the overlapping window. The rejected samples remain
  in the archive. [Quiet threshold miss](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_095550_i59-vt102-x64-flip-osrev0c-ab/results.json)
  [Compiler overlap](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_100522_i59-vt102-x64-flip-osrev0t-ab/results.json)

The Product uses a two-buffer immediate flip chain and completes
`EndDraw` and `Present(0, 0)` in the same measured frame. DXGI may replace
older queued frames. The native Product and full local solution rebuild
replay the exact final source before admission.
[DXGI Present queue behavior](https://learn.microsoft.com/windows/win32/api/dxgi/nf-dxgi-idxgiswapchain-present#flip-presentation-model-queue)

#### Signed dependency graph and overlay review

The pinned Zig 0.17.0 `lib-vt-packages` step ran offline against the verified
patched source and signed `--system` package directory. The x64 host used
the locked ReleaseFast and feature flags for both Windows MSVC target
triples. The two reachability reports have SHA-256
`fff2017f272d3a6dc9d80b917a123ec1ea20960116c127b708086b178e539433`.
The reports identify reachable files and build inputs. Native PE admission
checks the actual DLL exports, machine, size and imports separately.

| Input | Selected path and notice disposition |
|---|---|
| Ghostty and Unicode | The library root and Unicode build configuration are reachable. The package ships Ghostty and Unicode notices. |
| Wuffs 0.4.0-alpha.10 | The Zig wrapper and Wuffs C source are reachable. The package ships the signed bundle's Wuffs notice. |
| uucode 0.2.0 | The root, types, configuration, and Unicode table storage are reachable. The package ships uucode and Björn Hoehrmann notices. |
| translate_c 2.0.0 and Aro | Translation uses Aro as a build input. Zig reports `c_builtins.zig` and `helpers.zig` as reachable, and the translate_c license matches the shipped Zig notice byte for byte. The package also retains the Aro notice. |
| Highway 1.2.0 and simdutf 9.0.0 | Both have empty reachability sets with `-Dsimd=false`. Highway's licenses remain in the signed bundle. The archive scan verified simdutf's MIT and Apache licenses and vendor inventory `5f6dadce965c67f2635e30297032b7bd0189771c7a72a68cd5e990537467a819`. |
| Pixels | The signed bundle omits Pixels. The Wuffs wrapper reaches its Pixels import only for Wuffs' own standalone tests. The portable closure removes the incumbent Pixels notice. |

The release descriptor records transport hashes, package content inventories,
and package license paths and hashes. The lock binds the ordered seven
notices, Windows outputs, and selected build flags. All eight archive layout
contracts passed on the exact source, including traversal and Windows
aliases, required paths, archive mutation, and links. The 106-case archive,
lifecycle and review suite also exercised interrupted staging and stale
input rejection. Raw graph, layout and identity reports are under
`.build/I59/dependency-graph-af61a1241/`.
[Signed release descriptor](../../../External/TerminalEngine/GhosttyVtReleaseCandidate.v1.json)
[Runtime lock](../../../External/TerminalEngine/GhosttyRuntimeLock.v1.json)

The pristine and applied archive review found a public Terminal maximum of
48 and a public Kitty data maximum of 2. The corresponding C and Zig
private selectors agree on 49 and 50 and on 3 through 6. The overlay has
372 insertions and 26 deletions across eight files, within the five-concern,
16-file and 2,500-line caps. The selector review binds descriptor SHA-256
`585fd1c471da4d1cbf654c33c1ae89804967bb5688fbe62979757d645918dc69` and
patched inventory SHA-256
`37c3bc164b1fd7f5022e34f842f1d68a92cdcb034c6e1319c5c640ca2b264fd1`.
The exact C/Zig selector witness is
`.build/I59/dependency-graph-af61a1241/overlay-abi-review.json`.

#### Exact x64 original speed gate on 2026-12-07

The test-enabled x64 Release Product at `79918b1ef` has receipt SHA-256
`95fce7229214cbc59f8f6d09a8a07f2b790bcea8ed0adc32f98227f8f3a21475`.
All 191 retained output files matched the receipt. Terminal self-tests passed
181 cases, including the thread-local modifier fixture with its original
keyboard state restored. The preceding fixture's negative run failed both
modifier assertions as expected.

Both orders passed the fresh paired validator and the original frozen
ceilings after five warmups and exactly 200 samples per metric. Each fresh
pair used Windows `10.0.26300.10075`, NVIDIA driver `32.0.16.2147`, and the
same 120/60 Hz display configuration. The frozen run predates the Windows
servicing and driver changes. The test kept the original PTY and snapshot
digests, corpus, and frame timing through `EndDraw` and `Present(0, 0)`.

| Metric, p95 | Original ceiling | Incumbent-first incumbent | Incumbent-first candidate | Candidate-first incumbent | Candidate-first candidate |
|---|---:|---:|---:|---:|---:|
| VT ingest | 982 µs | 1,217 µs | 646 µs | 1,061 µs | 501 µs |
| Snapshot | 3,981 µs | 3,749 µs | 3,017 µs | 3,742 µs | 3,119 µs |
| Hosted render | 7,478 µs | 14,714 µs | 860 µs | 17,221 µs | 884 µs |

- Incumbent first [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_130257_i59-incumbent-x64-flip-final9mix-ab/results.json) and [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_130309_i59-vt102-x64-flip-final9mix-ab/results.json).
- Candidate first [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_130211_i59-vt102-x64-flip-final9mix-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_130219_i59-incumbent-x64-flip-final9mix-ba/results.json).

The process sampler recorded zero compiler activity and concurrent DxUi
graphics tests across the paired measurements. The run permitted that
observed graphics activity and retained the original acquisition and
acceptance logic. The observer log
`.build/I59/dwm-probe/flip-final9mix-load.jsonl` has SHA-256
`54183a55bd68a60be733824cf626f7a0b69ed0d87e2ca0068c0bd3250b14350d`.

The first exact pair passed incumbent-first at 1,093 µs for hosted render.
Candidate-first reached 11,290 µs and failed that original ceiling.
Filtered ETW during a subsequent diagnostic captured 616 candidate
Presents. `Present(0, 0)` took 71 µs p95 and up to 10,254 µs. The other
frame stages in that trace took at most 1,313 µs individually. The incumbent
`Present(1, 0)` took 14,609 µs p95 in the same diagnostic. The retained ETW
file `.build/I59/dwm-probe/final9-immediate-presents-filtered.etl` has
SHA-256 `5b612920e3f79b563d5a09215566e955e37a939c737cbe6e58fb0ead84192359`.
[First incumbent-first candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_104243_i59-vt102-x64-flip-final9-ab/results.json)
[First candidate-first candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_104347_i59-vt102-x64-flip-final9-ba/results.json)
[Filtered ETW pair candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_105150_i59-vt102-x64-trace9f-ba/results.json)

#### Exact portable packages and runtime rollback on 2026-12-07

The exact test-disabled x64 and native ARM64 Release Products built from
`79918b1ef` completed clean portable extraction and startup smoke.
Verification bound `Terminal.dll`, `ghostty-vt.dll`, the runtime identity
and all seven notice bytes to their build receipts and offline archive
proofs. Warm reuse and forced offline rebuild produced the same runtime
DLL on each architecture. The ARM64 upstream probe validated 217 Zig ABI
types. [Native product evidence](https://github.com/RedSalamanders/RedSalamander/actions/runs/47800179602/job/146563908225)

| Portable ZIP | SHA-256 | Test-disabled Release receipt SHA-256 |
|---|---|---|
| `RedSalamander-7.0.9-x64-Portable.zip` | `bbbd368bd6a8c2c580c2f59ccdcc8cd9f5b7a25b7884a5bd84d5f199a9ca7e69` | `d89bac75a4c0c1dcc16f13bc705ec82031d2e0730b164ba1372adf327fc31713` |
| `RedSalamander-7.0.9-ARM64-Portable.zip` | `4b6df650231a7c47a08d262ca53ab72b462d6fc175385795b2650085daa65f59` | `617dd748cbc512a3e10cfcd6ee7929b3728b754b8f51952bf060931e0b0a79a4` |

Both native rollback drills rejected the mixed runtime with exit 1 and
restored the 231-file incumbent tuple with exit 0. The incumbent PTY and
snapshot digests matched after restoration. The x64 receipt and drill
are retained under `.build/I59/x64-product-rollback-95fce7229214/`. The
native drill and verified package inventory are retained under
`.build/I59/hosted/47800179602/`.

#### Native ARM64 original speed and Commands retry on 2026-12-07

The immediate-flip ARM64 Product met the original hosted-render ceiling
and missed both compute ceilings on `79918b1ef`. The adjacent replay built
both products first, then ran the same corpus 17 seconds apart. It
reproduced both compute misses with the same exact Product source and
matching behavior digests.

| Metric, p95 | Original ARM64 ceiling | Preceding source `f4ef80fa3` | Exact `79918b1ef` | Adjacent replay of `79918b1ef` |
|---|---:|---:|---:|---:|---:|
| VT ingest | 829 µs | 1,332 µs | 1,208 µs | 1,280 µs |
| Snapshot | 4,344 µs | 5,029 µs | 5,299 µs | 5,364 µs |
| Hosted render | 3,838 µs | 3,715 µs | 3,260 µs | 3,332 µs |

- Preceding source [incumbent](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_102648_i59-incumbent-arm64/results.json) and [candidate](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_104559_i59-vt102-arm64/results.json).
- Exact source [incumbent](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_114207_i59-incumbent-arm64/results.json) and [candidate](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_120018_i59-vt102-arm64/results.json).
- Adjacent replay [incumbent](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_125922_i59-incumbent-arm64/results.json), [candidate](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_125939_i59-vt102-arm64/results.json), and [hosted job](https://github.com/RedSalamanders/RedSalamander/actions/runs/47814342301/job/146612558785).

The adjacent incumbent and candidate ingest medians were 830 and 684 µs.
The candidate's 10th to 90th percentile range grew from 799–865 µs to
371–1,226 µs. Snapshot median grew from 3,946 to 4,722 µs and peak
private memory from 20.5 to 32.8 MiB. The earlier, pre-flip 1.0.2
Product used the same ARM64 runtime DLL and recorded 810, 4,079, and
3,491 µs at p95 for ingest, snapshot, and hosted render. The fallback
experiment isolates presentation between these exact-source measurements.
[Pre-flip candidate](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261205_150302_i59-vt102-arm64/results.json)

The first representative Commands group passed 10 cases. The embedded
Terminal group encountered two distinct WSL updater processes during
desktop preparation. The run used its single authorized close and
stopped before launching that group; the third group remained pending.
The dedicated retry stages the same pinned ARM64 WSL package used by
Full Release before it admits the desktop. It runs the exact Product
source and retains all case assertions and the one-close boundary.
[Exact Commands retry](https://github.com/RedSalamanders/RedSalamander/actions/runs/47825620482/job/146651817847)

The native pair experiment selects the existing HWND target for automatic
presentation through Microsoft Basic Render (`0x1414:0x008c`). It keeps
immediate flip on hardware and explicit WARP flip for lifecycle probes.
The experiment and both exact Full Release jobs were still running when
this packet was archived. Runtime admission still requires a passing
original ARM64 comparison, representative Commands, and both Full
Release reports.
[Renderer experiment](https://github.com/RedSalamanders/RedSalamander/actions/runs/47826826690)
[Native Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/47800180748)

#### Release-note behavior on the packaged x64 DLL

A native MSVC caller loaded the packaged `ghostty-vt.dll` with SHA-256
`2a7761a099925438d6349870f63de0c9127ad9f596e66918b6395953944d6a27`.
Six untimed C ABI cases passed. Mode 2027 placed the text-default emoji
base and skin-tone modifier in one two-column grapheme. The next glyph
started in column three. Row shifts preserved the soft-wrap markers.
Inserting a row inside left and right margins preserved its prompt mark
and the Kitty placeholder outside the margins. An OSC 72 query received
no reply, and subsequent text and ordinary PTY replies reached their
expected destinations.

The independent C API keeps a shell prompt on resize by default. A shell
that sends `OSC 133;A;redraw=1` opts in to prompt clearing during resize.
The first probe inherited the application-level redraw default and failed.
The corrected witness verifies both C API cases, including preserved output
and cursor row during the opt-in redraw. Its source and logs are retained
in `.build/I59/release-note-semantics-x64-2a7761a0/`. The source SHA-256
is `f2aefc7b59ff031e654d399cc9d1d32b97cdc1c85fe4611db4bf73fbb799020c`.
These results characterize the runtime grid and PTY effects. The Product
gates separately validate hosting, copy, UI Automation and visual behavior.

#### Native ARM64 compatibility renderer on 2026-12-07

The Microsoft Basic Render compatibility experiment at `7fca00b31` used
the HWND target and passed the original ARM64 ceilings and the adjacent
fresh pair. Each leg ran five warmups and 200 samples on native Windows
ARM64. The same corpus produced the original PTY and snapshot digests.
The test-enabled candidate receipt is
`7264ce1a6097562bb92e44a1f3b6c2069c83cbc8b0b4b783113ae90a0546a2d4`.
The mixed runtime was rejected and all 231 restored incumbent files matched.
[Native renderer experiment](https://github.com/RedSalamanders/RedSalamander/actions/runs/47826826690/job/146655214029)

| p95 | Original ARM64 ceiling | Fresh incumbent | Compatibility candidate |
|---|---:|---:|---:|
| VT ingest | 829 µs | 512 µs | 196 µs |
| Snapshot | 4,344 µs | 2,970 µs | 2,948 µs |
| Hosted render | 3,838 µs | 3,048 µs | 3,147 µs |

[Experiment incumbent](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_134814_i59-incumbent-arm64/results.json)
[Experiment candidate](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_134826_i59-vt102-arm64/results.json)

`f29710520` integrates the tested selection rule and the native test
workflow changes. Automatic presentation uses the HWND compatibility
target when the actual adapter identifies Microsoft Basic Render
(`0x1414:0x008c`). The RTX 5080 tests use immediate flip. Lifecycle
coverage can still explicitly request WARP flip. Both runtime DLLs
retain their reviewed raw SHA-256 identities.

The integrated `f29710520` native ARM64 Release pair also passed the
fresh validator and all three frozen ceilings. It used the HWND
compatibility target and adjacent same-machine timing with matching
behavior controls. The candidate receipt SHA-256 is
`2414287130ec1eddcb6bd9e84f746b0ecb01a64b2f709c4bca77753b35b63e1a`.

| p95 | Original ARM64 ceiling | Fresh incumbent | Integrated candidate |
|---|---:|---:|---:|
| VT ingest | 829 µs | 868 µs | 386 µs |
| Snapshot | 4,344 µs | 4,070 µs | 4,018 µs |
| Hosted render | 3,838 µs | 3,784 µs | 3,767 µs |

The integrated ARM64 candidate's render p95 was 71 µs below the
original ceiling. Peak private memory was 21.5 MiB, compared with
21.2 MiB in the fresh incumbent. Rollback again rejected the mixed
runtime and restored all 231 verified incumbent files with the original
PTY and snapshot digests.
[Integrated incumbent](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_145909_i59-incumbent-arm64/results.json)
[Integrated candidate](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261207_145926_i59-vt102-arm64/results.json)
[Integrated ARM64 speed and rollback](https://github.com/RedSalamanders/RedSalamander/actions/runs/47835167482/job/146684050182)

#### Integrated x64 original speed gate and rollback on 2026-12-07

The exact `f29710520` test-enabled x64 Release build finished with zero
warnings and zero errors. All 181 focused Terminal self-tests passed.
The retained build receipt ID is
`86cfc67eb4364f4f68e17201577bcf26361d31376a3b88c58c6b8db834c79b36`.
Both orders passed the fresh pair validator and all three original ceilings
using the same 200-sample corpus and complete `EndDraw` and Present frame
boundary. The workstation reported Windows `10.0.26300.10075`, NVIDIA
driver `32.0.16.2147`, and the same 120/60 Hz display configuration.

| p95 | Original x64 ceiling | Incumbent-first incumbent | Incumbent-first candidate | Candidate-first incumbent | Candidate-first candidate |
|---|---:|---:|---:|---:|---:|
| VT ingest | 982 µs | 1,139 µs | 736 µs | 1,304 µs | 676 µs |
| Snapshot | 3,981 µs | 3,816 µs | 3,300 µs | 4,101 µs | 3,606 µs |
| Hosted render | 7,478 µs | 13,613 µs | 1,023 µs | 15,111 µs | 1,447 µs |

- Incumbent first [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_141027_i59-incumbent-x64-flip-f297-ab/results.json) and [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_141244_i59-vt102-x64-flip-f297-ab/results.json).
- Candidate first [candidate](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_140620_i59-vt102-x64-flip-f297-ba/results.json) and [incumbent](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261207_140759_i59-incumbent-x64-flip-f297-ba/results.json).

The sampler recorded active DxUi graphics tests and zero compiler records
during all four measured legs. The original measurements and candidate
runs used the same sample count. Nearest-rank p99 and max describe tail
behavior alongside the original p95 gate.

| Source and order | VT ingest p50 / p95 / p99 / max, µs | Snapshot p50 / p95 / p99 / max, µs | Hosted render p50 / p95 / p99 / max, µs | Peak working set / private, MiB |
|---|---:|---:|---:|---:|
| x64 frozen Product | 656 / 892 / 1,004 / 1,075 | 2,970 / 3,619 / 3,862 / 3,979 | 5,119 / 6,798 / 7,185 / 7,608 | 49.95 / 67.80 |
| x64 1.0.2, incumbent first | 525 / 736 / 896 / 1,035 | 2,949 / 3,300 / 3,388 / 3,457 | 712 / 1,023 / 1,208 / 1,401 | 56.06 / 68.90 |
| x64 1.0.2, candidate first | 448 / 676 / 754 / 1,106 | 3,040 / 3,606 / 4,477 / 5,576 | 872 / 1,447 / 2,221 / 2,251 | 57.06 / 70.50 |
| ARM64 frozen Product | 725 / 753 / 803 / 871 | 3,911 / 3,949 / 4,034 / 4,105 | 3,396 / 3,489 / 3,597 / 4,226 | 35.34 / 20.31 |
| ARM64 1.0.2, integrated | 356 / 386 / 425 / 480 | 3,957 / 4,018 / 4,119 / 4,230 | 3,653 / 3,767 / 3,908 / 4,009 | 34.66 / 21.46 |

The x64 candidate-first snapshot tail increased relative to the original
Product. Both x64 orders pass the original snapshot p95 ceiling. The
ARM64 candidate p95 render and snapshot remain within the original
ceilings. Each archived leg retained one placement accounting for 736
bytes, and the final Kitty conversion queue had zero bytes. The observer log
`.build/I59/dwm-probe/flip-f297-load.jsonl` has SHA-256
`8e94c1134cb873788fdae3f15ceb1bf08a0eb1f919ddea51b51651036f3d54b8`.

The exact x64 rollback rejected the mixed runtime with exit 1, restored
all 231 files with exit 0, and reproduced the original PTY and snapshot
digests. The restored test-enabled build then passed all 162 incumbent
Terminal self-tests, including the interaction and lifecycle contracts.
Offline reuse left the runtime DLL timestamp intact and a forced
offline rebuild reproduced the original raw DLL SHA-256. The rollback
and restored Terminal results are in
`.build/I59/x64-product-rollback-86cfc67eb436/`.
Both ceiling reports and the offline proof are in
`.build/I59/fallback-x64-f29710520/`.

#### Integrated x64 portable package on 2026-12-07

The exact `f29710520` test-disabled x64 Release build finished with zero
warnings and zero errors. The portable ZIP passed clean-extraction startup,
native Ghostty load and export resolution, and all built-in plugin contracts.
The build receipt ID is
`156077c7f9c6ab9cb5e08c4843ddd1e71abb3f3bec1d3722baa9f9b93651096a`.
The ZIP SHA-256 is
`fbeaae4254af7470b71fdb3af9bb15dd497894091cc6e7a7e37ef5ebd25b36b8`.
The verification matches the exact Terminal DLL, the raw 1.0.2 DLL, the
runtime identity and all seven notice bytes against the build receipt and
the offline archive proof. The verified ZIP, receipt and logs are retained
in `.build/I59/fallback-x64-f29710520/portable-x64/`.

#### Integrated native ARM64 portable package on 2026-12-07

The exact `f29710520` test-disabled ARM64 Release build finished with zero
warnings and zero errors. The portable ZIP passed clean-extraction startup
and all built-in plugin contracts on native ARM64. Offline warm reuse kept
the original DLL timestamp. A forced offline rebuild reproduced the exact
raw DLL SHA-256. Native Zig reran the placement allocator witness and
reported six growths and 22,808 retained bytes.
[Native ARM64 portable diagnostic](https://github.com/RedSalamanders/RedSalamander/actions/runs/47849832661/job/146771401958)

The build receipt ID is
`c4f66e2fd0c11a1b33c16d3e230415d889e2b4918209f7e6d2a520bc03fb3be0`.
The ZIP SHA-256 is
`791ab146d5db44a68d3ede01d1371c557e9d2afa6ab08199df8a448ac2ff7068`.
Artifact `16081849290` was retained and verified against the GitHub
SHA-256 `a50c2deabefbb16aa7f6899549b1d690ec154843e521dd72ee6b750d48c296c6`.
The exact Terminal and runtime DLLs, runtime identity and seven notices
match the Release build receipt and offline proof. The ZIP, receipt,
archive and job log are retained in `.build/I59/hosted/47849832661/`.

#### Commands retry and Full Release on 2026-12-07

The source-bound `79918b1ef` ARM64 Commands replay passed 181 native
Terminal self-tests. It then verified Microsoft-signed WSL `3.0.5.0` and
passed all ten `terminal_` Commands cases with a clean disk audit.
A OneDrive window on the disposable runner blocked desktop admission
before the second group launched. The third group remained pending.
[Previous Commands attempt](https://github.com/RedSalamanders/RedSalamander/actions/runs/47825620482/job/146651817847)

The exact `f29710520` Commands-only retry passed all 181 native ARM64
Terminal contracts. WSL `3.0.5.0` passed the package readiness check.
The three representative Commands groups passed 10, 4 and 1 cases
with zero failures, skips or disk-audit issues. The test-enabled Debug
build receipt ID is
`d65a7df60bc4bdb28757abb19040f7a02d3b9219b4b6e28dfd9d2a7258f58251`.
The artifact names, upstream digests and case-report hashes were verified
and retained in `.build/I59/hosted/47836286464/`.
[Passing Commands retry](https://github.com/RedSalamanders/RedSalamander/actions/runs/47836286464/job/146730949311)

The preceding `79918b1ef` x64 Full Release passed 3,132 cases with zero
failures and 74 skips. Its receipt-bound report contains 18 fresh entries
and all 15 representative Terminal Commands cases passed. The runner
summary SHA-256 is
`b110d74bf72020830ac7faf880501369812630a5ffdbd8fe370cff2ccb4d953b`.
[Preceding x64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/47800180748/job/146564006752)

The preceding `79918b1ef` ARM64 Full Release reported 3,132 passes,
one failure, and 73 skips. All 15 representative Terminal Commands
cases passed. The single failing case was `folderView_drop_integrity_guards`
at the same-folder Ctrl-drag content check. The runner summary SHA-256
is `b12170317ce1a1e0be71c12acafa4a099893dc139fafab3d4ee07b6a24656321`.
[Preceding ARM64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/47800180748/job/146564006204)

In a local x64 Release control on `f29710520`, the exact approved
no-activation FolderView case passed 18 of 20 repetitions. The two
failures reproduced the same-folder content check and the no-modifier
same-volume MOVE check. The test-only source `46a0c1f90` waits for the
queued operation's completion and the destination pane's enumeration
before checking the effects and issuing another valid drop. The corrected
x64 Release case passed 50 of 50 repetitions without activation. The
local test-enabled build receipt ID is
`cb41115a315236e409b79b9a86d49974547a304c664a0c96564b48d0ca5b301f`.
[Corrected-fixture native ARM64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/47853260156)

The exact `f29710520` x64 Full Release passed 3,133 cases with zero
failures, 73 skips and a clean disk audit. It executed all 18 entries
fresh and passed all 15 representative Terminal Commands and the
FolderView drop case. Its build receipt ID is
`a2d347e66b11e3fec98fd8cf9c7634bdc7e13c0480ce141076daa7e821ff23ce`.
The verified runner summary SHA-256 is
`53f56303b7976e558b63a2ecfb09ca12e9451e9cbba2796ce86cd9fbd0a623cc`.
[Integrated x64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/47835168051/job/146684168287)

The exact `f29710520` native ARM64 Full Release reported 3,128 passes,
one failure and 77 skips. The disk audit was clean. All 15 representative
Terminal Commands and `folderView_drop_integrity_guards` passed. The
failing `FileOps_ReviewRemediationContracts` scenario was
`matching-replacements`. It published four files and skipped one with
the expected bytes and no leftover artifacts. The Issues counters credited
one application to Replace older and three to Replace smaller. The
fixture's expected counts were two each. Its build receipt ID is
`f00d10852a4855f650fd8602530aec7630019aa46ef4de715b3758138d12b022`, and
the verified runner summary SHA-256 is
`37f295964e1ff476751e69b6f7e5228cbb596458745dc9641201702208b45dca`.
The archived trace and report are in `.build/I59/hosted/47835168051/`.
[Integrated ARM64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/47835168051/job/146684168828)

The collision fixture sets a task field before executing the transfer.
Execution recalculates its effective concurrency from the provider and
shared limits. The fixture assumes that the two grants are active when the
item matching both reaches the arbiter. A no-activation x64 replay on
`46a0c1f90` reproduced the same mismatch in four of eight observed
collision subchecks before its 18-minute timeout. Its partial trace and
archive retain the failures. The test-only source `6b5b78035` uses the
runner's saved-value helper to set and restore the runtime transfer limit.
It also verifies that the task used one worker and checks the original
rule counts, bytes, prompts and cleanup. The corrected x64 Release build
had zero warnings and zero errors, with build receipt ID
`8615c921d7a6a5b4783934c51d9289c78822222ea54b1d9fe6b23f87152e26ed`.
Six separate no-activation runs passed the complete case. Each recorded
four successful collision scenarios at concurrency one. An earlier run
stopped at the popup telemetry negative control before reaching the
collision fixture. The earlier failure and the six passing reports are
retained under `.build/I59/fileops-matching-corrected/` in the fixture
worktree.

The native ARM64 Full retry on `46a0c1f90` executed all 18 entries fresh
and reported 3,127 passes, two failures, and 77 skips with a clean disk
audit. All 15 representative Terminal Commands and the corrected
FolderView drop case passed. The File Operations trace repeated the
`matching-replacements` mismatch with one Replace older and three Replace
smaller decisions. The byte, publication, skip, and cleanup checks passed.
The other failure was `settings_save_queue_serializes_coalesces_and_flushes`.
Its ordering child archived a passing case body and logged a message-loop
exit of zero. The parent observed process exit `0xC0000005` and failed the
case. The verified build receipt is
`8552fe79596975b521393984922604b9e065a26ba535554e00b47deb856415f9` and the
runner summary SHA-256 is
`af512aa864bf34d0bd2789605fe4e5d487c5b81e56d1ff77af21e8065e28ab32`.
The original report, child logs and failure trace are retained in
`.build/I59/hosted/47853260156/`.
[ARM64 Full retry with the FolderView fix](https://github.com/RedSalamanders/RedSalamander/actions/runs/47853260156/job/146747510920)

The native ARM64 Full run with both fixture corrections at `6b5b78035`
is queued. Its three changed files are in the test suite. An independent
native ARM64 Release diagnostic on that exact source runs the settings
case with its settings predecessors and then repeats the exact case
on fresh processes. It records faulting-module metadata for the owned
executable if Windows reports an application error.
[ARM64 settings-save process exit replay](https://github.com/RedSalamanders/RedSalamander/actions/runs/47918273491/job/146974042245)

Both integrated portable diagnostics passed native smoke and byte-identity
checks. The manual native ASan Debug workflow uses `f29710520` on both
architectures and checks the seeded detector before the ordinary contracts.
[Integrated ARM64 pair](https://github.com/RedSalamanders/RedSalamander/actions/runs/47835167482)
[Native ARM64 Full Release with both fixture fixes](https://github.com/RedSalamanders/RedSalamander/actions/runs/47888413565)
[Native ASan Debug](https://github.com/RedSalamanders/RedSalamander/actions/runs/47854499351)

The local x64 Release PrePush run executed 14 selected noninteractive
entries on `f29710520`, with 1,871 passed cases, zero failures and 31
skips. The runner's controlled build refresh produced receipt ID
`030c61965ef51586c147b6795d195a9d7022cb7a6e33d6ba252403da8d7435a8`.
The scoped verdict was `PASSED` and the repository verdict was
`NOT_EVALUATED` with exit 2. Four interactive entries remained pending.
The historical disk audit found 15 items in the shared test root. Two
were the direct I59 FolderView runs, which were subsequently archived
with identical result hashes. The other 13 belonged to separate runs
or root-level files. The original audit and both verdicts are retained
in `.build/I59/fallback-x64-f29710520/prepush/`.

#### Formatter and private selector checks on 2026-12-07

The current Terminal source references 60 reviewed public data/option
selectors and six private selectors in the generated headers. The
private output types are `size_t` for all four Kitty placement counters
and limits (`3`–`6`), matching `usize` in Zig. The private terminal
options use `const GhosttyKittyPlacementLimits*` and `const bool*` for
`49` and `50`. Zig and MSVC compile-time guards pin their assignments.
[Typed overlay](../../../Tools/TerminalEngine/Patches/Ghostty-Vt102-WindowsPrivateRuntime.patch)
[Caller declarations](../../../Plugins/Terminal/TerminalRuntimeLoader.cpp)

An MSVC C witness used the exact packaged x64 DLL and its headers. The
selection formatter reported five required bytes and the exact-size retry
returned `alpha`. A separate formatter retained the two complete rows
while the partial selection remained active. Clearing the selection
option restored the same complete output on the first formatter. The
three controls passed. The source and result are retained in
`.build/I59/formatter-state-x64-2a7761a0/`.

Product copy uses its own formatter and clears its selection option on
scope exit. Find and UI Automation share `formatScreen()` and use the
other formatter. The C witness covers the formatter behavior, with the
product interaction exercised separately.
[Product formatters](../../../Plugins/Terminal/TerminalVt.cpp)
[Find snapshot caller](../../../Plugins/Terminal/Terminal.cpp)

#### Runtime Release admission on 2026-12-08

Native ARM64 Full Release passed on `6b5b78035` with 3,133 passes,
zero failures, and 73 skips. All 18 entries were fresh and the disk
audit was clean. All 15 Terminal Commands, the FolderView drop case,
the settings-save case, and the File Operations remediation case passed.
The four collision scenarios used one effective worker and the overlapping
case counted two Replace older and two Replace smaller decisions. The
verified build receipt is
`d3fd4736b09205740a48ad3fcb173e02529bd1c4a3ba4dd8afe1cb3d387df691`.
The runner summary SHA-256 is
`f7c2a9ddb048e479453ecda35fd913dd4f6ded36231da193ff3b3dea844e6b17`.
The artifact and case verification are retained in
`.build/I59/hosted/47888413565/`.
[Passing ARM64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/47888413565/job/146871858718)

The ARM64 settings-save diagnostic passed the full 40-case settings
group on the same fixture source. All 40 passed without skips and
the disk audit was clean. Before the first of six standalone repeats, the
hosted desktop refused the unapproved OneDrive foreground window. The
workflow failed at desktop admission, and the original access violation
has no established faulting frame. The grouped result, interruption
and exact build receipt are retained in `.build/I59/hosted/47918273491/`.
[ARM64 settings diagnostic](https://github.com/RedSalamanders/RedSalamander/actions/runs/47918273491/job/146974042245)

Both native ASan Debug jobs built the exact `f29710520` source and detected
the seeded heap overflow. x64 ordinary qualification timed out at the
five-hour runner limit. ARM64 passed all 181 Terminal contracts and
reported 2,124 passes, three failures, and 30 skips overall. Its failing
entries were the ViewerPE expected-fatal child and the Commands and
File Operations coverage checks. Outcome, detector logs and archive
hashes are retained in `.build/I59/hosted/47854499351/`.
[ASan x64](https://github.com/RedSalamanders/RedSalamander/actions/runs/47854499351/job/146751833803)
[ASan ARM64](https://github.com/RedSalamanders/RedSalamander/actions/runs/47854499351/job/146751833043)

The runtime Release checkpoint uses the immutable `f29710520` Product with
the existing confirmation surface. Its x64 Full Release passed on that
source. ARM64 Full Release differs by the two integrated fixture commits
in three self-test files. The Terminal sources and dependency locks are
identical. The original speed comparisons, test-enabled receipts, portable
package receipts, seven runtime notices and both rollback rehearsals bind
the same reviewed runtime identities. The frozen P6 tuple in
`.build/I59/P6-runtime-checkpoint.json` is the baseline and rollback target
for P7 and P8. Production publishing still follows its native test and
ZIP job ordering.

#### DxUi question implementation on 2026-12-08

The pinned API 4 library hosts a lazily created modeless child for each
unsafe paste, clipboard write or hyperlink question. Each question
exposes native DxUi buttons and its own UI Automation surface. The two
Terminal hosts recognize the actual child before routing application
shortcuts. The current theme record supplies text, surfaces, selection,
accent and high contrast colors. DxUi supplies reduced motion. The
`ITerminal` record layouts and interface IDs are unchanged.

The question defers the response to the Terminal UI thread with its
request token. The live session, target window and visibility are
rechecked before application of the response. Enter, Space and Escape
complete on key release. Child output still reaches the Terminal
formatter, and pending clipboard and paste bytes are retired when
the question resolves or its owner closes.

The x64 test-enabled Release build and the focused run passed with
zero compiler warnings or errors and all 210 Terminal contracts
passing. The paired runtime DLL SHA-256 remained
`2a7761a099925438d6349870f63de0c9127ad9f596e66918b6395953944d6a27`.
The build receipt is
`3b2ffd15db224d1165be2d5b946ce72ac2f9ba923f229e319bd21b09675d0201`
and the raw reports are retained under `.build/I59/dxui-x64/`.
The hidden fixtures drove the real DxUi question HWNDs in both host
layouts, retained child output and input separation, rejected overlap
and stale responses, exercised repeated Enter and Escape, and verified
pending-payload cleanup on close. The Terminal source and localization
suite passed all 46 cases. P8 owns native Product admission, the
real-input desktop witnesses, comparative measurements and rollback.

#### DxUi qualification progress on 2026-12-08

The Windows x64 and ARM64 desktop witnesses passed keyboard, pointer,
clipboard and UI Automation on the actual embedded and floating hosts.
The ARM64 retry exercised both hosts under one governed desktop lease.
The runtime hashes matched the admitted P6 runtime on both architectures.
[Native x64 witness](https://github.com/RedSalamanders/RedSalamander/actions/runs/48018843219/job/147314873939) ·
[Native ARM64 witness](https://github.com/RedSalamanders/RedSalamander/actions/runs/48031972983/job/147359008296)

The original 200-sample corpus passed its frozen and fresh paired
ceilings in both execution orders. Times below are p95 in microseconds.

| Architecture and order | VT write | Snapshot copy | Hosted render |
|---|---:|---:|---:|
| x64 frozen ceilings | 982 | 3,981 | 7,478 |
| x64 incumbent first | 890 | 3,656 | 1,256 |
| x64 candidate first | 553 | 2,997 | 705 |
| ARM64 frozen ceilings | 829 | 4,344 | 3,838 |
| ARM64 incumbent first | 272 | 2,884 | 3,137 |
| ARM64 candidate first | 261 | 2,864 | 3,158 |

The x64 candidate was the audited Product at `e75c52010` with immediate
flip. Both x64 legs used the live Windows revision, held the original
ceilings, and excluded compiler overlap. The load logs recorded concurrent
DxUi graphics tests. Two attempts to obtain a fully quiet interval timed
out before measurement. The native ARM64 question Product at `91f8dde73`
used the HWND compatibility target. Its earlier fresh pair passed the
paired ceilings and missed the frozen hosted-render ceiling by 39 µs.
The accepted ARM64 repeat held the corpus, timing boundary and original
ceiling fixed and passed in both orders. The 231-file P0 runtime rollback
also passed again. The audit revision adds the exact rule for a hidden
test fixture. That revision changes only the Win32 UI audit script.
The x64 and ARM64 focused suites exercised explicit WARP flip creation,
presentation, zero-size suspension and resized presentation.
[ARM64 first measured replay](https://github.com/RedSalamanders/RedSalamander/actions/runs/48022281050/job/147326087397) ·
[ARM64 two-order replay](https://github.com/RedSalamanders/RedSalamander/actions/runs/48034729857/job/147368482569)

The archived runs retain both legs of each accepted order and the
first measured ARM64 miss. Each run includes its 200 raw samples per
metric, trace and performance metrics.
[x64 incumbent first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261208_104204_i59-vt102-x64-audit-e75-load-ab/results.json) ·
[x64 candidate first](../../../Measurements/TestRuns/4cb089111a23/Terminal/20261208_104523_i59-vt102-x64-audit-e75-load-ba/results.json) ·
[ARM64 incumbent first](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261208_104103_i59-vt102-arm64-ab/results.json) ·
[ARM64 candidate first](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261208_104128_i59-vt102-arm64-ba/results.json) ·
[First ARM64 miss](../../../Measurements/TestRuns/2b33e064be99/Terminal/20261208_094906_i59-vt102-arm64/results.json)

Same-runtime question measurements held the 1.0.2 DLL bytes fixed with
one cold observation, five warmup cycles and 100 measured cycles per leg.
On x64, steady first-frame p95 rose from 2.7 ms to 32.0–33.1 ms, and the
DxUi cold first frame took 74.5–82.1 ms. Cancel took 12.0–15.0 ms p95,
and settled redraw took 4.0–4.2 ms p95. The retained x64 process private
memory after settling was about 87–89 MiB, up from about 61 MiB.
Two later 1,006-cycle diagnostics completed with zero pending owned
messages and steady USER/GDI object counts from cycle 200. Private bytes
continued to grow slowly during those runs. On ARM64, first-frame p95 was
6.34 ms with DxUi and 9.52–9.75 ms at P6. Cancel took 2.0 ms p95, and
settled redraw took about 8.4 ms p95 with either presentation. The
raw question measurements are separate from the steady hosted-render gate.
[Native ARM64 question comparison](https://github.com/RedSalamanders/RedSalamander/actions/runs/48017196315/job/147309463471)

The first x64 and ARM64 DxUi Full Release jobs each returned 3,132 passes,
one failed tooling test and 73 skips. The audit required an exact
classification for the test-only hidden embedded pane parent. Both
focused audit tests and all 210 x64 Terminal contracts passed after the
audit fix. The final native Full Release retry uses `e75c52010`.
[First x64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/48009872172/job/147285046236) ·
[First ARM64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/48009872172/job/147285046290) ·
[Final Full Release retry](https://github.com/RedSalamanders/RedSalamander/actions/runs/48035269442)

The final x64 Full Release passed with 3,132 passes, zero failures and
74 skips. All 18 suites ran fresh, including 1,570 tooling tests. The
additional File Operations skip was the hosted volume's unknown storage
kind. The final native ARM64 Full Release completes the two-architecture qualification.
[Final x64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/48035269442/job/147370435000) ·
[Final ARM64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/48035269442/job/147370435864)

The x64 tests-disabled portable ZIP passed native clean-extraction
startup, CLI help and built-in plugin contracts. The question-only
rollback restored all 179 files from the exact P6 ZIP. Both packages
had the same DLL, runtime identity and seven runtime notices. The restored
package passed native smoke again, and the retained exact P6 test-enabled
build passed all 181 scoped Terminal contracts in the rollback rehearsal.
The local package, speed and rollback receipts are indexed in
`.build/I59/current-runtime-qualification.json`. The native ARM64 portable
ZIP also passed clean-extraction startup and plugin contracts. It binds
the signed source and dependency archives, the 209 exports, all seven
runtime notices, and the byte-identical forced offline rebuild of the
admitted ARM64 DLL. The question-only rollback restored all 179 P6 files
with the same runtime and notices. The restored package passed native
clean-extraction smoke using the source-bound tests-disabled harness
and the marked test root from portable qualification.
[ARM64 portable qualification](https://github.com/RedSalamanders/RedSalamander/actions/runs/48043617918/job/147399006967) ·
[ARM64 question-only rollback](https://github.com/RedSalamanders/RedSalamander/actions/runs/48064612431/job/147471250268)

The standalone ARM64 settings-save retry on the P6 runtime passed five
fresh process runs. One launch was blocked by an unapproved foreground
surface before executing its case. The five admitted runs completed
with zero application crash events. The earlier grouped settings replay
passed all 40 cases.
[Standalone settings-save retry](https://github.com/RedSalamanders/RedSalamander/actions/runs/48047917087/job/147413789103)

#### Final native qualification on 2026-12-08

The audited Product completed native ARM64 Full Release with 3,133
passes, zero failures and 73 skips. All 18 validation entries
ran fresh. The archive and build receipt bind the same Product source
as the final x64 Full Release and the tests-disabled portable ZIPs.
[Native ARM64 Full Release](https://github.com/RedSalamanders/RedSalamander/actions/runs/48035269442/job/147370435864)

I15 and I51 own the earlier Terminal qualification records. I56 owns
hosted publication acceptance.
[I15](../WIP/Terminal_GhosttyUpgradeReviewRemediation_2026-08-28.md) ·
[I51](../WIP/Terminal_Ghostty140_Integration_2026-10-28.md) ·
[I56](../WIP/CI_HostedAcceptance_2026-10-31.md)

### Implementation acceptance

- [x] P0 baseline and rollback packet.
- [x] P1 authenticated library-aware release/descriptor/status model.
- [x] P2 correct build/dependency/notice closure.
- [x] P3 reviewed five-concern overlay with collision-free private ABI.
- [x] P4 adapted plugin and native x64/ARM64 ABI proof.
- [x] P5 source-bound runtime correctness, Full and original Product performance pair.
- [x] P6 admitted 1.0.2 Product/package and verified runtime rollback.
- [x] P7 proven API 4 hosting and graphical questions in both hosts.
- [x] P8 question-specific qualification, final original-baseline speed gate,
      verified question-only rollback, enduring specs, and reviewed Done admission.

Document checks performed while authoring are recorded at the end of this
document. They establish documentation/inventory integrity only. They do not
check off any implementation acceptance item.

## Appendix A. Complete target function inventory

This inventory contains all 209 native public names from the release symbol baseline and all five Wasm-only helpers. “Loaded” means the current lookup table requires the name; it does not imply every selector or capability is used. `ghostty_alloc` is used through a copied callback function pointer, so a search for direct member calls alone would incorrectly classify it as unused. No Wasm helper is part of the Windows export expectation.

| Target native function | Current adoption / migration disposition | Public header |
|---|---|---|
| `ghostty_alloc` | Loaded; declaration unchanged | `allocator.h` |
| `ghostty_build_info` | Loaded; declaration unchanged | `build_info.h` |
| `ghostty_cell_get` | Loaded; declaration unchanged | `screen.h` |
| `ghostty_cell_get_multi` | Not loaded; optional or validation-only | `screen.h` |
| `ghostty_color_contrast` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_luminance` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_palette_default` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_palette_generate` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_parse` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_parse_palette_entry` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_parse_x11` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_perceived_luminance` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_rgb_get` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_scheme_report_encode` | Not loaded; optional or validation-only | `color_scheme.h` |
| `ghostty_color_x11_name_count` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_color_x11_names` | Not loaded; optional or validation-only | `color.h` |
| `ghostty_focus_encode` | Not loaded; optional or validation-only | `focus.h` |
| `ghostty_formatter_format` | Not loaded; optional or validation-only | `formatter.h` |
| `ghostty_formatter_format_alloc` | Not loaded; optional or validation-only | `formatter.h` |
| `ghostty_formatter_format_buf` | Loaded; declaration unchanged | `formatter.h` |
| `ghostty_formatter_free` | Loaded; declaration unchanged | `formatter.h` |
| `ghostty_formatter_get` | Not loaded; optional or validation-only | `formatter.h` |
| `ghostty_formatter_set` | Not loaded; migration addition | `formatter.h` |
| `ghostty_formatter_terminal_new` | Loaded; declaration changes | `formatter.h` |
| `ghostty_free` | Loaded; declaration unchanged | `allocator.h` |
| `ghostty_grid_ref_cell` | Not loaded; optional or validation-only | `grid_ref.h` |
| `ghostty_grid_ref_graphemes` | Not loaded; optional or validation-only | `grid_ref.h` |
| `ghostty_grid_ref_hyperlink_uri` | Loaded; parameter-name-only change | `grid_ref.h` |
| `ghostty_grid_ref_row` | Not loaded; optional or validation-only | `grid_ref.h` |
| `ghostty_grid_ref_style` | Not loaded; optional or validation-only | `grid_ref.h` |
| `ghostty_key_encoder_encode` | Loaded; declaration changes | `key/encoder.h` |
| `ghostty_key_encoder_free` | Loaded; declaration unchanged | `key/encoder.h` |
| `ghostty_key_encoder_new` | Loaded; declaration unchanged | `key/encoder.h` |
| `ghostty_key_encoder_set` | Not loaded; optional or validation-only | `key/encoder.h` |
| `ghostty_key_encoder_set_from_terminal` | Not loaded; migration addition | `key/encoder.h` |
| `ghostty_key_event_free` | Loaded; declaration unchanged | `key/event.h` |
| `ghostty_key_event_get_action` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_get_composing` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_get_consumed_mods` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_get_key` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_get_mods` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_get_unshifted_codepoint` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_get_utf8` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_new` | Loaded; declaration unchanged | `key/event.h` |
| `ghostty_key_event_set_action` | Loaded; declaration changes | `key/event.h` |
| `ghostty_key_event_set_composing` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_set_consumed_mods` | Not loaded; optional or validation-only | `key/event.h` |
| `ghostty_key_event_set_key` | Loaded; declaration changes | `key/event.h` |
| `ghostty_key_event_set_mods` | Loaded; declaration changes | `key/event.h` |
| `ghostty_key_event_set_unshifted_codepoint` | Loaded; declaration changes | `key/event.h` |
| `ghostty_key_event_set_utf8` | Loaded; declaration changes | `key/event.h` |
| `ghostty_kitty_graphics_animation_tick` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_kitty_graphics_get` | Loaded; declaration unchanged | `kitty_graphics.h` |
| `ghostty_kitty_graphics_image` | Loaded; declaration unchanged | `kitty_graphics.h` |
| `ghostty_kitty_graphics_image_get` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_kitty_graphics_image_get_multi` | Loaded; declaration unchanged | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_get` | Loaded; declaration unchanged | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_get_multi` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_grid_size` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_iterator_free` | Loaded; declaration unchanged | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_iterator_new` | Loaded; declaration unchanged | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_iterator_set` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_next` | Loaded; declaration unchanged | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_pixel_size` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_rect` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_render_info` | Loaded; declaration unchanged | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_source_rect` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_kitty_graphics_placement_viewport_pos` | Not loaded; optional or validation-only | `kitty_graphics.h` |
| `ghostty_mode_report_encode` | Not loaded; optional or validation-only | `modes.h` |
| `ghostty_mouse_encoder_encode` | Loaded; declaration changes | `mouse/encoder.h` |
| `ghostty_mouse_encoder_free` | Loaded; declaration unchanged | `mouse/encoder.h` |
| `ghostty_mouse_encoder_new` | Loaded; declaration unchanged | `mouse/encoder.h` |
| `ghostty_mouse_encoder_reset` | Not loaded; optional or validation-only | `mouse/encoder.h` |
| `ghostty_mouse_encoder_set` | Not loaded; migration addition | `mouse/encoder.h` |
| `ghostty_mouse_encoder_set_from_terminal` | Not loaded; migration addition | `mouse/encoder.h` |
| `ghostty_mouse_event_clear_button` | Loaded; declaration changes | `mouse/event.h` |
| `ghostty_mouse_event_free` | Loaded; declaration unchanged | `mouse/event.h` |
| `ghostty_mouse_event_get_action` | Not loaded; optional or validation-only | `mouse/event.h` |
| `ghostty_mouse_event_get_button` | Not loaded; optional or validation-only | `mouse/event.h` |
| `ghostty_mouse_event_get_mods` | Not loaded; optional or validation-only | `mouse/event.h` |
| `ghostty_mouse_event_get_position` | Not loaded; optional or validation-only | `mouse/event.h` |
| `ghostty_mouse_event_new` | Loaded; declaration unchanged | `mouse/event.h` |
| `ghostty_mouse_event_set_action` | Loaded; declaration changes | `mouse/event.h` |
| `ghostty_mouse_event_set_button` | Loaded; declaration changes | `mouse/event.h` |
| `ghostty_mouse_event_set_mods` | Loaded; declaration changes | `mouse/event.h` |
| `ghostty_mouse_event_set_position` | Loaded; declaration changes | `mouse/event.h` |
| `ghostty_osc_command_data` | Not loaded; optional or validation-only | `osc.h` |
| `ghostty_osc_command_type` | Not loaded; optional or validation-only | `osc.h` |
| `ghostty_osc_end` | Not loaded; optional or validation-only | `osc.h` |
| `ghostty_osc_free` | Not loaded; optional or validation-only | `osc.h` |
| `ghostty_osc_new` | Not loaded; optional or validation-only | `osc.h` |
| `ghostty_osc_next` | Not loaded; optional or validation-only | `osc.h` |
| `ghostty_osc_reset` | Not loaded; optional or validation-only | `osc.h` |
| `ghostty_osc_set` | Not loaded; optional or validation-only | `osc.h` |
| `ghostty_paste_encode` | Loaded; declaration changes | `paste.h` |
| `ghostty_paste_is_safe` | Loaded; declaration unchanged | `paste.h` |
| `ghostty_render_state_begin_update` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_clean` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_end_update` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_free` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_get` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_get_multi` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_image_get` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_image_get_multi` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_image_iterator_free` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_image_iterator_new` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_image_iterator_next` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_new` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_cells_free` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_cells_get` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_cells_get_multi` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_row_cells_new` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_cells_next` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_cells_select` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_row_get` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_get_multi` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_row_iterator_free` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_iterator_new` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_iterator_next` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_row_iterator_next_dirty` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_render_state_row_set` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_set` | Loaded; declaration unchanged | `render.h` |
| `ghostty_render_state_update` | Not loaded; optional or validation-only | `render.h` |
| `ghostty_row_get` | Not loaded; optional or validation-only | `screen.h` |
| `ghostty_row_get_multi` | Not loaded; optional or validation-only | `screen.h` |
| `ghostty_search_feed` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_free` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_get` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_get_multi` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_new` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_run` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_select_next` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_select_prev` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_set` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_search_tick` | Not loaded; optional or validation-only | `search.h` |
| `ghostty_selection_gesture_event` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_selection_gesture_event_free` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_selection_gesture_event_new` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_selection_gesture_event_set` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_selection_gesture_free` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_selection_gesture_get` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_selection_gesture_get_multi` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_selection_gesture_new` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_selection_gesture_reset` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_sgr_attribute_tag` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_sgr_attribute_value` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_sgr_free` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_sgr_new` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_sgr_next` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_sgr_reset` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_sgr_set_params` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_sgr_unknown_full` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_sgr_unknown_partial` | Not loaded; optional or validation-only | `sgr.h` |
| `ghostty_size_report_encode` | Not loaded; optional or validation-only | `size_report.h` |
| `ghostty_sized_init` | Not loaded; optional or validation-only | `types.h` |
| `ghostty_snapshot_decoder_decode` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_decoder_free` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_decoder_get` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_decoder_get_multi` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_decoder_new` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_decoder_new_buf` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_decoder_next` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_decoder_ready` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_decoder_set` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_encode` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_encode_alloc` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_snapshot_encode_buf` | Not loaded; optional or validation-only | `snapshot.h` |
| `ghostty_style_default` | Not loaded; optional or validation-only | `style.h` |
| `ghostty_style_is_default` | Not loaded; optional or validation-only | `style.h` |
| `ghostty_sys_log_stderr` | Not loaded; optional or validation-only | `sys.h` |
| `ghostty_sys_set` | Loaded; declaration unchanged | `sys.h` |
| `ghostty_terminal_compress` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_terminal_compression_activity` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_terminal_continuation_alloc` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_terminal_continuation_buf` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_terminal_continuation_write` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_terminal_free` | Loaded; declaration unchanged | `terminal.h` |
| `ghostty_terminal_get` | Loaded; declaration unchanged | `terminal.h` |
| `ghostty_terminal_get_multi` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_terminal_grid_ref` | Loaded; declaration unchanged | `terminal.h` |
| `ghostty_terminal_grid_ref_track` | Loaded; declaration unchanged | `terminal.h` |
| `ghostty_terminal_new` | Loaded; declaration unchanged | `terminal.h` |
| `ghostty_terminal_paste` | Not loaded; optional or validation-only | `paste.h` |
| `ghostty_terminal_point_from_grid_ref` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_terminal_reset` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_terminal_resize` | Loaded; declaration unchanged | `terminal.h` |
| `ghostty_terminal_scroll_viewport` | Loaded; declaration changes | `terminal.h` |
| `ghostty_terminal_select_all` | Loaded; declaration unchanged | `selection.h` |
| `ghostty_terminal_select_line` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_terminal_select_output` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_terminal_select_word` | Loaded; declaration unchanged | `selection.h` |
| `ghostty_terminal_select_word_between` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_terminal_selection_adjust` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_terminal_selection_contains` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_terminal_selection_equal` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_terminal_selection_order` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_terminal_selection_ordered` | Not loaded; optional or validation-only | `selection.h` |
| `ghostty_terminal_set` | Loaded; declaration unchanged | `terminal.h` |
| `ghostty_terminal_vt_write` | Loaded; declaration unchanged | `terminal.h` |
| `ghostty_terminal_vt_write_until` | Not loaded; optional or validation-only | `terminal.h` |
| `ghostty_tracked_grid_ref_free` | Loaded; declaration unchanged | `grid_ref_tracked.h` |
| `ghostty_tracked_grid_ref_has_value` | Not loaded; optional or validation-only | `grid_ref_tracked.h` |
| `ghostty_tracked_grid_ref_point` | Not loaded; optional or validation-only | `grid_ref_tracked.h` |
| `ghostty_tracked_grid_ref_set` | Not loaded; optional or validation-only | `grid_ref_tracked.h` |
| `ghostty_tracked_grid_ref_snapshot` | Loaded; declaration unchanged | `grid_ref_tracked.h` |
| `ghostty_type_json` | Not loaded; optional or validation-only | `types.h` |
| `ghostty_unicode_codepoint_width` | Not loaded; optional or validation-only | `unicode.h` |
| `ghostty_unicode_grapheme_width` | Not loaded; optional or validation-only | `unicode.h` |
| `ghostty_version` | Not loaded; migration addition | `build_info.h` |

Wasm-only declarations, all outside the native product:

- `ghostty_wasm_alloc`
- `ghostty_wasm_free`
- `ghostty_wasm_alloc_opaque`
- `ghostty_wasm_free_opaque`
- `ghostty_wasm_take_opaque`

## Appendix B. Every incumbent loader requirement

All 71 current required symbols are mapped below. References identify representative real call sites, including test-enabled diagnostics embedded in `Terminal.cpp`; they do not claim that every listed occurrence is a shipping call. Loader lookup locations are the primary evidence of requirement.

| Current required export | Representative consumer or indirection | Target action |
|---|---|---|
| `ghostty_build_info` | `TerminalRuntimeLoader.cpp:548` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_new` | `Terminal.cpp:1538` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_free` | `Terminal.cpp:1528` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_resize` | `Terminal.cpp:788` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_set` | `Terminal.cpp:1667` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_get` | `Terminal.cpp:801` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_grid_ref` | `Terminal.cpp:1630` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_grid_ref_hyperlink_uri` | `Terminal.cpp:1631` | Keep; output parameter name only |
| `ghostty_terminal_grid_ref_track` | `Terminal.cpp:1764` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_tracked_grid_ref_free` | `Terminal.cpp:1500` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_tracked_grid_ref_snapshot` | `Terminal.cpp:1765` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_vt_write` | `Terminal.cpp:269` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_select_word` | `TerminalVt.cpp:135` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_select_all` | `Terminal.cpp:1744` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_terminal_selection_format_buf` | `Terminal.cpp:1755` | Replace with `ghostty_formatter_set + ghostty_formatter_format_buf` |
| `ghostty_terminal_scroll_viewport` | `Terminal.cpp:808` | Adapt declaration and callers (Appendix C) |
| `ghostty_paste_is_safe` | `Terminal.cpp:1737` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_paste_encode` | `Terminal.cpp:1738` | Adapt declaration and callers (Appendix C) |
| `ghostty_render_state_new` | `Terminal.cpp:1539` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_free` | `Terminal.cpp:1524` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_begin_update` | `Terminal.cpp:1575` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_end_update` | `Terminal.cpp:1575` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_get` | `Terminal.cpp:1577` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_set` | `TerminalVt.cpp:2160` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_iterator_new` | `Terminal.cpp:1540` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_iterator_free` | `Terminal.cpp:1520` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_iterator_next` | `Terminal.cpp:1578` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_get` | `Terminal.cpp:1578` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_set` | `TerminalVt.cpp:2157` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_cells_new` | `Terminal.cpp:1540` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_cells_free` | `Terminal.cpp:1516` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_cells_next` | `Terminal.cpp:1579` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_render_state_row_cells_get` | `Terminal.cpp:1585` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_cell_get` | `TerminalVt.cpp:1924` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_key_encoder_new` | `Terminal.cpp:1541` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_key_encoder_free` | `Terminal.cpp:1512` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_key_encoder_setopt_from_terminal` | `Terminal.cpp:1720` | Replace with `ghostty_key_encoder_set_from_terminal` |
| `ghostty_key_encoder_encode` | `Terminal.cpp:1723` | Adapt declaration and callers (Appendix C) |
| `ghostty_key_event_new` | `Terminal.cpp:1542` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_key_event_free` | `Terminal.cpp:1508` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_key_event_set_action` | `Terminal.cpp:1715` | Adapt declaration and callers (Appendix C) |
| `ghostty_key_event_set_key` | `Terminal.cpp:1716` | Adapt declaration and callers (Appendix C) |
| `ghostty_key_event_set_mods` | `Terminal.cpp:1717` | Adapt declaration and callers (Appendix C) |
| `ghostty_key_event_set_utf8` | `Terminal.cpp:1718` | Adapt declaration and callers (Appendix C) |
| `ghostty_key_event_set_unshifted_codepoint` | `Terminal.cpp:1719` | Adapt declaration and callers (Appendix C) |
| `ghostty_mouse_encoder_new` | `Terminal.cpp:1542` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_mouse_encoder_free` | `Terminal.cpp:1504` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_mouse_encoder_setopt` | `Terminal.cpp:1777` | Replace with `ghostty_mouse_encoder_set` |
| `ghostty_mouse_encoder_setopt_from_terminal` | `Terminal.cpp:1770` | Replace with `ghostty_mouse_encoder_set_from_terminal` |
| `ghostty_mouse_encoder_encode` | `Terminal.cpp:1787` | Adapt declaration and callers (Appendix C) |
| `ghostty_mouse_event_new` | `Terminal.cpp:1543` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_mouse_event_free` | `Terminal.cpp:1492` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_mouse_event_set_action` | `Terminal.cpp:1781` | Adapt declaration and callers (Appendix C) |
| `ghostty_mouse_event_set_button` | `Terminal.cpp:1782` | Adapt declaration and callers (Appendix C) |
| `ghostty_mouse_event_clear_button` | `TerminalVt.cpp:317` | Adapt declaration and callers (Appendix C) |
| `ghostty_mouse_event_set_mods` | `Terminal.cpp:1783` | Adapt declaration and callers (Appendix C) |
| `ghostty_mouse_event_set_position` | `Terminal.cpp:1784` | Adapt declaration and callers (Appendix C) |
| `ghostty_alloc` | `TerminalRuntimeLoader.cpp:171 (copied allocator callback)` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_free` | `Terminal.cpp:2426` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_sys_set` | `TerminalRuntimeLoader.cpp:565` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_kitty_graphics_get` | `Terminal.cpp:1851` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_kitty_graphics_image` | `Terminal.cpp:1857` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_kitty_graphics_image_get_multi` | `Terminal.cpp:1864` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_kitty_graphics_placement_iterator_new` | `Terminal.cpp:1544` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_kitty_graphics_placement_iterator_free` | `Terminal.cpp:1496` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_kitty_graphics_placement_next` | `Terminal.cpp:1852` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_kitty_graphics_placement_get` | `Terminal.cpp:1856` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_kitty_graphics_placement_render_info` | `TerminalVt.cpp:1299` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_formatter_terminal_new` | `Terminal.cpp:2758` | Adapt declaration and callers (Appendix C) |
| `ghostty_formatter_format_buf` | `TerminalVt.cpp:1134` | Keep; recompile and validate selector/pointee contracts |
| `ghostty_formatter_free` | `Terminal.cpp:2910` | Keep; recompile and validate selector/pointee contracts |

## Appendix C. Complete function declaration changes

All 10 additions, six removals and 30 textual changes are included. Parameter renames are labeled separately; unchanged function text is not evidence that enum-keyed pointee contracts or layouts are unchanged.

### C.1 Added native functions

| Function | 1.0 declaration |
|---|---|
| `ghostty_version` | `const char *ghostty_version(void)` |
| `ghostty_formatter_set` | `GhosttyResult ghostty_formatter_set(GhosttyFormatter formatter, GhosttyFormatterOption option, const void* value)` |
| `ghostty_formatter_get` | `GhosttyResult ghostty_formatter_get(GhosttyFormatter formatter, GhosttyFormatterOption option, void* out)` |
| `ghostty_key_encoder_set` | `GhosttyResult ghostty_key_encoder_set(GhosttyKeyEncoder encoder, GhosttyKeyEncoderOption option, const void *value)` |
| `ghostty_key_encoder_set_from_terminal` | `GhosttyResult ghostty_key_encoder_set_from_terminal(GhosttyKeyEncoder encoder, GhosttyTerminal terminal)` |
| `ghostty_mouse_encoder_set` | `GhosttyResult ghostty_mouse_encoder_set(GhosttyMouseEncoder encoder, GhosttyMouseEncoderOption option, const void *value)` |
| `ghostty_mouse_encoder_set_from_terminal` | `GhosttyResult ghostty_mouse_encoder_set_from_terminal(GhosttyMouseEncoder encoder, GhosttyTerminal terminal)` |
| `ghostty_search_select_next` | `GhosttyResult ghostty_search_select_next(GhosttySearch search)` |
| `ghostty_search_select_prev` | `GhosttyResult ghostty_search_select_prev(GhosttySearch search)` |
| `ghostty_sized_init` | `void ghostty_sized_init(void* ptr, size_t size)` |

### C.2 Removed native functions

| Function | Replacement / disposition |
|---|---|
| `ghostty_key_encoder_setopt` | `ghostty_key_encoder_set` |
| `ghostty_key_encoder_setopt_from_terminal` | `ghostty_key_encoder_set_from_terminal` |
| `ghostty_mouse_encoder_setopt` | `ghostty_mouse_encoder_set` |
| `ghostty_mouse_encoder_setopt_from_terminal` | `ghostty_mouse_encoder_set_from_terminal` |
| `ghostty_terminal_selection_format_buf` | `ghostty_formatter_set + ghostty_formatter_format_buf` |
| `ghostty_terminal_selection_format_alloc` | `ghostty_formatter_set + ghostty_formatter_format_alloc` |

### C.3 Changed declarations

| Function | Current declaration | 1.0 declaration | Review classification |
|---|---|---|---|
| `ghostty_color_scheme_report_encode` | `GhosttyResult ghostty_color_scheme_report_encode( GhosttyColorScheme scheme, char* buf, size_t buf_len, size_t* out_written)` | `GhosttyResult ghostty_color_scheme_report_encode( GhosttyColorScheme scheme, uint8_t* buf, size_t buf_len, size_t* out_written)` | Unused today: public contract changed |
| `ghostty_focus_encode` | `GhosttyResult ghostty_focus_encode( GhosttyFocusEvent event, char* buf, size_t buf_len, size_t* out_written)` | `GhosttyResult ghostty_focus_encode( GhosttyFocusEvent event, uint8_t* buf, size_t buf_len, size_t* out_written)` | Unused today: public contract changed |
| `ghostty_formatter_terminal_new` | `GhosttyResult ghostty_formatter_terminal_new( const GhosttyAllocator* allocator, GhosttyFormatter* formatter, GhosttyTerminal terminal, GhosttyFormatterTerminalOptions options)` | `GhosttyResult ghostty_formatter_terminal_new( const GhosttyAllocator* allocator, GhosttyFormatter* formatter, GhosttyTerminal terminal)` | Loaded: must adapt |
| `ghostty_grid_ref_graphemes` | `GhosttyResult ghostty_grid_ref_graphemes(const GhosttyGridRef *ref, uint32_t *buf, size_t buf_len, size_t *out_len)` | `GhosttyResult ghostty_grid_ref_graphemes(const GhosttyGridRef *ref, uint32_t *buf, size_t buf_len, size_t *out_written)` | Parameter name only |
| `ghostty_grid_ref_hyperlink_uri` | `GhosttyResult ghostty_grid_ref_hyperlink_uri( const GhosttyGridRef *ref, uint8_t *buf, size_t buf_len, size_t *out_len)` | `GhosttyResult ghostty_grid_ref_hyperlink_uri( const GhosttyGridRef *ref, uint8_t *buf, size_t buf_len, size_t *out_written)` | Parameter name only |
| `ghostty_key_encoder_encode` | `GhosttyResult ghostty_key_encoder_encode(GhosttyKeyEncoder encoder, GhosttyKeyEvent event, char *out_buf, size_t out_buf_size, size_t *out_len)` | `GhosttyResult ghostty_key_encoder_encode(GhosttyKeyEncoder encoder, GhosttyKeyEvent event, uint8_t *buf, size_t buf_len, size_t *out_written)` | Loaded: must adapt |
| `ghostty_key_event_set_action` | `void ghostty_key_event_set_action(GhosttyKeyEvent event, GhosttyKeyAction action)` | `GhosttyResult ghostty_key_event_set_action(GhosttyKeyEvent event, GhosttyKeyAction action)` | Loaded: must adapt |
| `ghostty_key_event_set_key` | `void ghostty_key_event_set_key(GhosttyKeyEvent event, GhosttyKey key)` | `GhosttyResult ghostty_key_event_set_key(GhosttyKeyEvent event, GhosttyKey key)` | Loaded: must adapt |
| `ghostty_key_event_set_mods` | `void ghostty_key_event_set_mods(GhosttyKeyEvent event, GhosttyMods mods)` | `GhosttyResult ghostty_key_event_set_mods(GhosttyKeyEvent event, GhosttyMods mods)` | Loaded: must adapt |
| `ghostty_key_event_set_consumed_mods` | `void ghostty_key_event_set_consumed_mods(GhosttyKeyEvent event, GhosttyMods consumed_mods)` | `GhosttyResult ghostty_key_event_set_consumed_mods(GhosttyKeyEvent event, GhosttyMods consumed_mods)` | Unused today: public contract changed |
| `ghostty_key_event_set_composing` | `void ghostty_key_event_set_composing(GhosttyKeyEvent event, bool composing)` | `GhosttyResult ghostty_key_event_set_composing(GhosttyKeyEvent event, bool composing)` | Unused today: public contract changed |
| `ghostty_key_event_set_utf8` | `void ghostty_key_event_set_utf8(GhosttyKeyEvent event, const char *utf8, size_t len)` | `GhosttyResult ghostty_key_event_set_utf8(GhosttyKeyEvent event, GhosttyString utf8)` | Loaded: must adapt |
| `ghostty_key_event_get_utf8` | `const char *ghostty_key_event_get_utf8(GhosttyKeyEvent event, size_t *len)` | `GhosttyString ghostty_key_event_get_utf8(GhosttyKeyEvent event)` | Unused today: public contract changed |
| `ghostty_key_event_set_unshifted_codepoint` | `void ghostty_key_event_set_unshifted_codepoint(GhosttyKeyEvent event, uint32_t codepoint)` | `GhosttyResult ghostty_key_event_set_unshifted_codepoint(GhosttyKeyEvent event, uint32_t codepoint)` | Loaded: must adapt |
| `ghostty_mode_report_encode` | `GhosttyResult ghostty_mode_report_encode( GhosttyMode mode, GhosttyModeReportState state, char* buf, size_t buf_len, size_t* out_written)` | `GhosttyResult ghostty_mode_report_encode( GhosttyMode mode, GhosttyModeReportState state, uint8_t* buf, size_t buf_len, size_t* out_written)` | Unused today: public contract changed |
| `ghostty_mouse_encoder_reset` | `void ghostty_mouse_encoder_reset(GhosttyMouseEncoder encoder)` | `GhosttyResult ghostty_mouse_encoder_reset(GhosttyMouseEncoder encoder)` | Unused today: public contract changed |
| `ghostty_mouse_encoder_encode` | `GhosttyResult ghostty_mouse_encoder_encode(GhosttyMouseEncoder encoder, GhosttyMouseEvent event, char *out_buf, size_t out_buf_size, size_t *out_len)` | `GhosttyResult ghostty_mouse_encoder_encode(GhosttyMouseEncoder encoder, GhosttyMouseEvent event, uint8_t *buf, size_t buf_len, size_t *out_written)` | Loaded: must adapt |
| `ghostty_mouse_event_set_action` | `void ghostty_mouse_event_set_action(GhosttyMouseEvent event, GhosttyMouseAction action)` | `GhosttyResult ghostty_mouse_event_set_action(GhosttyMouseEvent event, GhosttyMouseAction action)` | Loaded: must adapt |
| `ghostty_mouse_event_set_button` | `void ghostty_mouse_event_set_button(GhosttyMouseEvent event, GhosttyMouseButton button)` | `GhosttyResult ghostty_mouse_event_set_button(GhosttyMouseEvent event, GhosttyMouseButton button)` | Loaded: must adapt |
| `ghostty_mouse_event_clear_button` | `void ghostty_mouse_event_clear_button(GhosttyMouseEvent event)` | `GhosttyResult ghostty_mouse_event_clear_button(GhosttyMouseEvent event)` | Loaded: must adapt |
| `ghostty_mouse_event_get_button` | `bool ghostty_mouse_event_get_button(GhosttyMouseEvent event, GhosttyMouseButton *out_button)` | `GhosttyResult ghostty_mouse_event_get_button(GhosttyMouseEvent event, GhosttyMouseButton *out_button)` | Unused today: public contract changed |
| `ghostty_mouse_event_set_mods` | `void ghostty_mouse_event_set_mods(GhosttyMouseEvent event, GhosttyMods mods)` | `GhosttyResult ghostty_mouse_event_set_mods(GhosttyMouseEvent event, GhosttyMods mods)` | Loaded: must adapt |
| `ghostty_mouse_event_set_position` | `void ghostty_mouse_event_set_position(GhosttyMouseEvent event, GhosttyMousePosition position)` | `GhosttyResult ghostty_mouse_event_set_position(GhosttyMouseEvent event, GhosttyMousePosition position)` | Loaded: must adapt |
| `ghostty_osc_command_data` | `bool ghostty_osc_command_data(GhosttyOscCommand command, GhosttyOscCommandData data, void *out)` | `GhosttyResult ghostty_osc_command_data(GhosttyOscCommand command, GhosttyOscCommandData data, void *out)` | Unused today: public contract changed |
| `ghostty_terminal_paste` | `GhosttyResult ghostty_terminal_paste( GhosttyTerminal terminal, const GhosttyPaste* paste, bool* out_written)` | `GhosttyResult ghostty_terminal_paste( GhosttyTerminal terminal, const GhosttyPaste* paste, bool* out_pasted)` | Parameter name only |
| `ghostty_paste_encode` | `GhosttyResult ghostty_paste_encode( char* data, size_t data_len, bool bracketed, char* buf, size_t buf_len, size_t* out_written)` | `GhosttyResult ghostty_paste_encode( char* data, size_t data_len, bool bracketed, uint8_t* buf, size_t buf_len, size_t* out_written)` | Loaded: must adapt |
| `ghostty_terminal_select_output` | `GhosttyResult ghostty_terminal_select_output( GhosttyTerminal terminal, GhosttyGridRef ref, GhosttySelection* out_selection)` | `GhosttyResult ghostty_terminal_select_output( GhosttyTerminal terminal, const GhosttyGridRef* ref, GhosttySelection* out_selection)` | Unused today: public contract changed |
| `ghostty_sgr_attribute_tag` | `GhosttySgrAttributeTag ghostty_sgr_attribute_tag(GhosttySgrAttribute attr)` | `GhosttySgrAttributeTag ghostty_sgr_attribute_tag( const GhosttySgrAttribute* attr)` | Unused today: public contract changed |
| `ghostty_size_report_encode` | `GhosttyResult ghostty_size_report_encode( GhosttySizeReportStyle style, GhosttySizeReportSize size, char* buf, size_t buf_len, size_t* out_written)` | `GhosttyResult ghostty_size_report_encode( GhosttySizeReportStyle style, const GhosttySizeReportSize* size, uint8_t* buf, size_t buf_len, size_t* out_written)` | Unused today: public contract changed |
| `ghostty_terminal_scroll_viewport` | `void ghostty_terminal_scroll_viewport(GhosttyTerminal terminal, GhosttyTerminalScrollViewport behavior)` | `GhosttyResult ghostty_terminal_scroll_viewport( GhosttyTerminal terminal, GhosttyTerminalScrollViewport behavior)` | Loaded: must adapt |

## Appendix D. Complete enum change review

Enums were compared by member name and effective value, including old implicit values. Every changed existing enum group and all added/removed enum types are recorded. The `INT_MAX` sentinel is shown as 2147483647; it is a type-width guard, not an allocated usable option number.

### GhosttyBuildInfo

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_BUILD_INFO_FEATURE_SNAPSHOT` | — | `11` | Added/renamed |
| `GHOSTTY_BUILD_INFO_FEATURE_FORMATTER` | — | `12` | Added/renamed |
| `GHOSTTY_BUILD_INFO_FEATURE_SELECTION` | — | `13` | Added/renamed |
| `GHOSTTY_BUILD_INFO_FEATURE_SEARCH` | — | `14` | Added/renamed |
| `GHOSTTY_BUILD_INFO_FEATURE_RENDER_STATE` | — | `15` | Added/renamed |
| `GHOSTTY_BUILD_INFO_FEATURE_INPUT_ENCODE` | — | `16` | Added/renamed |
| `GHOSTTY_BUILD_INFO_FEATURE_COLOR` | — | `17` | Added/renamed |
| `GHOSTTY_BUILD_INFO_FEATURE_GRID_INTROSPECTION` | — | `18` | Added/renamed |
| `GHOSTTY_BUILD_INFO_FEATURE_GLYPH_PROTOCOL` | — | `19` | Added/renamed |

### GhosttyKeyEncoderOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_KEY_ENCODER_OPT_CURSOR_KEY_APPLICATION` | `0` | `1` | Value changed |
| `GHOSTTY_KEY_ENCODER_OPT_KEYPAD_KEY_APPLICATION` | `1` | `2` | Value changed |
| `GHOSTTY_KEY_ENCODER_OPT_IGNORE_KEYPAD_WITH_NUMLOCK` | `2` | `3` | Value changed |
| `GHOSTTY_KEY_ENCODER_OPT_ALT_ESC_PREFIX` | `3` | `4` | Value changed |
| `GHOSTTY_KEY_ENCODER_OPT_MODIFY_OTHER_KEYS_STATE_2` | `4` | `5` | Value changed |
| `GHOSTTY_KEY_ENCODER_OPT_KITTY_FLAGS` | `5` | `6` | Value changed |
| `GHOSTTY_KEY_ENCODER_OPT_MACOS_OPTION_AS_ALT` | `6` | `7` | Value changed |
| `GHOSTTY_KEY_ENCODER_OPT_BACKARROW_KEY_MODE` | `7` | `8` | Value changed |
| `GHOSTTY_KEY_ENCODER_OPT_INVALID` | — | `0` | Added/renamed |

### GhosttyKittyGraphicsPlacementIteratorOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_ITERATOR_OPTION_LAYER` | `0` | — | Removed/renamed |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_ITERATOR_OPTION_MAX_VALUE` | `2147483647` | — | Removed/renamed |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_ITERATOR_OPT_INVALID` | — | `0` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_ITERATOR_OPT_LAYER` | — | `1` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_ITERATOR_OPT_MAX_VALUE` | — | `2147483647` | Added/renamed |

### GhosttyKittyGraphicsImageData

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_KITTY_IMAGE_DATA_INVALID` | `0` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_ID` | `1` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_NUMBER` | `2` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_WIDTH` | `3` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_HEIGHT` | `4` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_FORMAT` | `5` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_COMPRESSION` | `6` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_DATA_PTR` | `7` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_DATA_LEN` | `8` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_GENERATION` | `9` | — | Removed/renamed |
| `GHOSTTY_KITTY_IMAGE_DATA_MAX_VALUE` | `2147483647` | — | Removed/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_INVALID` | — | `0` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_ID` | — | `1` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_NUMBER` | — | `2` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_WIDTH` | — | `3` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_HEIGHT` | — | `4` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_FORMAT` | — | `5` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_COMPRESSION` | — | `6` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_PIXELS` | — | `7` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_EXPECTED_LEN` | — | `8` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_GENERATION` | — | `9` | Added/renamed |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_MAX_VALUE` | — | `2147483647` | Added/renamed |

### GhosttyMouseEncoderOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_MOUSE_ENCODER_OPT_EVENT` | `0` | `1` | Value changed |
| `GHOSTTY_MOUSE_ENCODER_OPT_FORMAT` | `1` | `2` | Value changed |
| `GHOSTTY_MOUSE_ENCODER_OPT_SIZE` | `2` | `3` | Value changed |
| `GHOSTTY_MOUSE_ENCODER_OPT_ANY_BUTTON_PRESSED` | `3` | `4` | Value changed |
| `GHOSTTY_MOUSE_ENCODER_OPT_TRACK_LAST_CELL` | `4` | `5` | Value changed |
| `GHOSTTY_MOUSE_ENCODER_OPT_INVALID` | — | `0` | Added/renamed |

### GhosttyOscOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_OSC_OPT_UNKNOWN_MAX_BYTES` | `0` | `1` | Value changed |
| `GHOSTTY_OSC_OPT_INVALID` | — | `0` | Added/renamed |

### GhosttyRenderStateOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_RENDER_STATE_OPTION_DIRTY` | `0` | — | Removed/renamed |
| `GHOSTTY_RENDER_STATE_OPTION_OVERSCAN` | `1` | — | Removed/renamed |
| `GHOSTTY_RENDER_STATE_OPTION_MAX_VALUE` | `2147483647` | — | Removed/renamed |
| `GHOSTTY_RENDER_STATE_OPT_INVALID` | — | `0` | Added/renamed |
| `GHOSTTY_RENDER_STATE_OPT_DIRTY` | — | `1` | Added/renamed |
| `GHOSTTY_RENDER_STATE_OPT_OVERSCAN` | — | `2` | Added/renamed |
| `GHOSTTY_RENDER_STATE_OPT_MAX_VALUE` | — | `2147483647` | Added/renamed |

### GhosttyRenderStateRowOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_RENDER_STATE_ROW_OPTION_DIRTY` | `0` | — | Removed/renamed |
| `GHOSTTY_RENDER_STATE_ROW_OPTION_MAX_VALUE` | `2147483647` | — | Removed/renamed |
| `GHOSTTY_RENDER_STATE_ROW_OPT_INVALID` | — | `0` | Added/renamed |
| `GHOSTTY_RENDER_STATE_ROW_OPT_DIRTY` | — | `1` | Added/renamed |
| `GHOSTTY_RENDER_STATE_ROW_OPT_MAX_VALUE` | — | `2147483647` | Added/renamed |

### GhosttySearchData

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_SEARCH_DATA_STATUS` | `0` | `1` | Value changed |
| `GHOSTTY_SEARCH_DATA_NEEDLE` | `1` | `2` | Value changed |
| `GHOSTTY_SEARCH_DATA_TOTAL_MATCHES` | `2` | `3` | Value changed |
| `GHOSTTY_SEARCH_DATA_SELECTED_INDEX` | `3` | `4` | Value changed |
| `GHOSTTY_SEARCH_DATA_SELECTED_MATCH` | `4` | `5` | Value changed |
| `GHOSTTY_SEARCH_DATA_MATCHES` | `5` | `6` | Value changed |
| `GHOSTTY_SEARCH_DATA_VIEWPORT_MATCHES` | `6` | `7` | Value changed |
| `GHOSTTY_SEARCH_DATA_SELECT_SCROLL` | `7` | `8` | Value changed |
| `GHOSTTY_SEARCH_DATA_INVALID` | — | `0` | Added/renamed |

### GhosttySearchOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_SEARCH_OPT_NEEDLE` | `0` | `1` | Value changed |
| `GHOSTTY_SEARCH_OPT_SELECT_SCROLL` | `3` | `4` | Value changed |
| `GHOSTTY_SEARCH_OPT_SELECT_NEXT` | `1` | — | Removed/renamed |
| `GHOSTTY_SEARCH_OPT_SELECT_PREV` | `2` | — | Removed/renamed |
| `GHOSTTY_SEARCH_OPT_INVALID` | — | `0` | Added/renamed |

### GhosttySelectionGestureData

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_SELECTION_GESTURE_DATA_CLICK_COUNT` | `0` | `1` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_DATA_DRAGGED` | `1` | `2` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_DATA_AUTOSCROLL` | `2` | `3` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_DATA_BEHAVIOR` | `3` | `4` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_DATA_ANCHOR` | `4` | `5` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_DATA_INVALID` | — | `0` | Added/renamed |

### GhosttySelectionGestureEventOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_REF` | `0` | `1` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_POSITION` | `1` | `2` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_REPEAT_DISTANCE` | `2` | `3` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_TIME_NS` | `3` | `4` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_REPEAT_INTERVAL_NS` | `4` | `5` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_WORD_BOUNDARY_CODEPOINTS` | `5` | `6` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_BEHAVIORS` | `6` | `7` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_RECTANGLE` | `7` | `8` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_GEOMETRY` | `8` | `9` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_VIEWPORT` | `9` | `10` | Value changed |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_INVALID` | — | `0` | Added/renamed |

### GhosttySnapshotDecoderOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_SNAPSHOT_DECODER_OPT_MAX_CONTINUATION_BYTES` | `0` | `1` | Value changed |
| `GHOSTTY_SNAPSHOT_DECODER_OPT_RETAIN_CONTINUATION` | `1` | `2` | Value changed |
| `GHOSTTY_SNAPSHOT_DECODER_OPT_COMPRESS_HISTORY` | `2` | `3` | Value changed |
| `GHOSTTY_SNAPSHOT_DECODER_OPT_KITTY_IMAGE_STORAGE_LIMIT` | `3` | `4` | Value changed |
| `GHOSTTY_SNAPSHOT_DECODER_OPT_INVALID` | — | `0` | Added/renamed |

### GhosttySysOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_SYS_OPT_USERDATA` | `0` | `1` | Value changed |
| `GHOSTTY_SYS_OPT_DECODE_PNG` | `1` | `2` | Value changed |
| `GHOSTTY_SYS_OPT_LOG` | `2` | `3` | Value changed |
| `GHOSTTY_SYS_OPT_RANDOM_SECURE` | `3` | `4` | Value changed |
| `GHOSTTY_SYS_OPT_INVALID` | — | `0` | Added/renamed |

### GhosttyTerminalScrollViewportTag

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_SCROLL_VIEWPORT_TOP` | `0` | — | Removed/renamed |
| `GHOSTTY_SCROLL_VIEWPORT_BOTTOM` | `1` | — | Removed/renamed |
| `GHOSTTY_SCROLL_VIEWPORT_DELTA` | `2` | — | Removed/renamed |
| `GHOSTTY_SCROLL_VIEWPORT_ROW` | `3` | — | Removed/renamed |
| `GHOSTTY_SCROLL_VIEWPORT_DELTA_PROMPT` | `4` | — | Removed/renamed |
| `GHOSTTY_SCROLL_VIEWPORT_MAX_VALUE` | `2147483647` | — | Removed/renamed |
| `GHOSTTY_TERMINAL_SCROLL_VIEWPORT_TOP` | — | `0` | Added/renamed |
| `GHOSTTY_TERMINAL_SCROLL_VIEWPORT_BOTTOM` | — | `1` | Added/renamed |
| `GHOSTTY_TERMINAL_SCROLL_VIEWPORT_DELTA` | — | `2` | Added/renamed |
| `GHOSTTY_TERMINAL_SCROLL_VIEWPORT_ROW` | — | `3` | Added/renamed |
| `GHOSTTY_TERMINAL_SCROLL_VIEWPORT_DELTA_PROMPT` | — | `4` | Added/renamed |
| `GHOSTTY_TERMINAL_SCROLL_VIEWPORT_MAX_VALUE` | — | `2147483647` | Added/renamed |

### GhosttyTerminalOption

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_TERMINAL_OPT_USERDATA` | `0` | `1` | Value changed |
| `GHOSTTY_TERMINAL_OPT_WRITE_PTY` | `1` | `2` | Value changed |
| `GHOSTTY_TERMINAL_OPT_BELL` | `2` | `3` | Value changed |
| `GHOSTTY_TERMINAL_OPT_ENQUIRY` | `3` | `4` | Value changed |
| `GHOSTTY_TERMINAL_OPT_XTVERSION` | `4` | `5` | Value changed |
| `GHOSTTY_TERMINAL_OPT_TITLE_CHANGED` | `5` | `6` | Value changed |
| `GHOSTTY_TERMINAL_OPT_SIZE` | `6` | `7` | Value changed |
| `GHOSTTY_TERMINAL_OPT_COLOR_SCHEME` | `7` | `8` | Value changed |
| `GHOSTTY_TERMINAL_OPT_DEVICE_ATTRIBUTES` | `8` | `9` | Value changed |
| `GHOSTTY_TERMINAL_OPT_TITLE` | `9` | `10` | Value changed |
| `GHOSTTY_TERMINAL_OPT_PWD` | `10` | `11` | Value changed |
| `GHOSTTY_TERMINAL_OPT_COLOR_FOREGROUND` | `11` | `12` | Value changed |
| `GHOSTTY_TERMINAL_OPT_COLOR_BACKGROUND` | `12` | `13` | Value changed |
| `GHOSTTY_TERMINAL_OPT_COLOR_CURSOR` | `13` | `14` | Value changed |
| `GHOSTTY_TERMINAL_OPT_COLOR_PALETTE` | `14` | `15` | Value changed |
| `GHOSTTY_TERMINAL_OPT_KITTY_IMAGE_STORAGE_LIMIT` | `15` | `16` | Value changed |
| `GHOSTTY_TERMINAL_OPT_KITTY_IMAGE_MEDIUM_FILE` | `16` | `17` | Value changed |
| `GHOSTTY_TERMINAL_OPT_KITTY_IMAGE_MEDIUM_TEMP_FILE` | `17` | `18` | Value changed |
| `GHOSTTY_TERMINAL_OPT_KITTY_IMAGE_MEDIUM_SHARED_MEM` | `18` | `19` | Value changed |
| `GHOSTTY_TERMINAL_OPT_APC_MAX_BYTES` | `19` | `20` | Value changed |
| `GHOSTTY_TERMINAL_OPT_APC_MAX_BYTES_KITTY` | `20` | `21` | Value changed |
| `GHOSTTY_TERMINAL_OPT_SELECTION` | `21` | `22` | Value changed |
| `GHOSTTY_TERMINAL_OPT_DEFAULT_CURSOR_STYLE` | `22` | `23` | Value changed |
| `GHOSTTY_TERMINAL_OPT_DEFAULT_CURSOR_BLINK` | `23` | `24` | Value changed |
| `GHOSTTY_TERMINAL_OPT_GLYPH_PROTOCOL` | `24` | `25` | Value changed |
| `GHOSTTY_TERMINAL_OPT_PWD_CHANGED` | `25` | `26` | Value changed |
| `GHOSTTY_TERMINAL_OPT_CLIPBOARD_WRITE` | `26` | `27` | Value changed |
| `GHOSTTY_TERMINAL_OPT_SCROLLBACK_MAX_BYTES` | `27` | `28` | Value changed |
| `GHOSTTY_TERMINAL_OPT_SCROLLBACK_MAX_LINES` | `28` | `29` | Value changed |
| `GHOSTTY_TERMINAL_OPT_DESKTOP_NOTIFICATION` | `29` | `30` | Value changed |
| `GHOSTTY_TERMINAL_OPT_PROGRESS_REPORT` | `30` | `31` | Value changed |
| `GHOSTTY_TERMINAL_OPT_CONTINUATION_MAX_BYTES` | `31` | `32` | Value changed |
| `GHOSTTY_TERMINAL_OPT_TITLE_REPORT` | `32` | `33` | Value changed |
| `GHOSTTY_TERMINAL_OPT_MODE_DEFAULT` | `33` | `34` | Value changed |
| `GHOSTTY_TERMINAL_OPT_MODE` | `34` | `35` | Value changed |
| `GHOSTTY_TERMINAL_OPT_UNKNOWN_SEQUENCE` | `35` | `36` | Value changed |
| `GHOSTTY_TERMINAL_OPT_UNKNOWN_MAX_BYTES` | `36` | `37` | Value changed |
| `GHOSTTY_TERMINAL_OPT_TERMINFO_NAME` | `37` | `38` | Value changed |
| `GHOSTTY_TERMINAL_OPT_CLIPBOARD_READ` | `38` | `39` | Value changed |
| `GHOSTTY_TERMINAL_OPT_CLIPBOARD_WRITE_MAX_BYTES` | `39` | `40` | Value changed |
| `GHOSTTY_TERMINAL_OPT_RESIZE_PULL_SCROLLBACK` | `40` | `41` | Value changed |
| `GHOSTTY_TERMINAL_OPT_RENDER_HOLD` | `41` | `42` | Value changed |
| `GHOSTTY_TERMINAL_OPT_SEMANTIC_PROMPT` | `42` | `43` | Value changed |
| `GHOSTTY_TERMINAL_OPT_RESET` | `43` | `44` | Value changed |
| `GHOSTTY_TERMINAL_OPT_XT_CHECKSUM_REPORT` | `44` | `45` | Value changed |
| `GHOSTTY_TERMINAL_OPT_XT_CHECKSUM_EXTENSION` | `45` | `46` | Value changed |
| `GHOSTTY_TERMINAL_OPT_PROGRAM_STATUS` | `46` | `47` | Value changed |
| `GHOSTTY_TERMINAL_OPT_RESIZE_WINDOW` | `47` | `48` | Value changed |
| `GHOSTTY_TERMINAL_OPT_INVALID` | — | `0` | Added/renamed |

### GhosttyTerminalData

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_TERMINAL_DATA_CURSOR_STYLE` | `10` | — | Removed/renamed |
| `GHOSTTY_TERMINAL_DATA_CURSOR_SGR_STYLE` | — | `10` | Added/renamed |

### GhosttyResult

| Member | Current | 1.0 | Change |
|---|---:|---:|---|
| `GHOSTTY_UNSUPPORTED` | — | `-8` | Added/renamed |

### Added enum types

- `GhosttyFormatterOption`: `GHOSTTY_FORMATTER_OPT_INVALID`=`0`; `GHOSTTY_FORMATTER_OPT_EMIT`=`1`; `GHOSTTY_FORMATTER_OPT_UNWRAP`=`2`; `GHOSTTY_FORMATTER_OPT_TRIM`=`3`; `GHOSTTY_FORMATTER_OPT_SELECTION`=`4`; `GHOSTTY_FORMATTER_OPT_EXTRAS`=`5`; `GHOSTTY_FORMATTER_OPT_MAX_VALUE`=`2147483647`.
- `GhosttyCursorStyle`: `GHOSTTY_CURSOR_STYLE_BAR`=`0`; `GHOSTTY_CURSOR_STYLE_BLOCK`=`1`; `GHOSTTY_CURSOR_STYLE_UNDERLINE`=`2`; `GHOSTTY_CURSOR_STYLE_BLOCK_HOLLOW`=`3`; `GHOSTTY_CURSOR_STYLE_MAX_VALUE`=`2147483647`.
- `GhosttyImageLayer`: `GHOSTTY_IMAGE_LAYER_BELOW_BACKGROUND`=`0`; `GHOSTTY_IMAGE_LAYER_BELOW_TEXT`=`1`; `GHOSTTY_IMAGE_LAYER_ABOVE_TEXT`=`2`; `GHOSTTY_IMAGE_LAYER_MAX_VALUE`=`2147483647`.

### Removed enum types

- `GhosttyKittyPlacementLayer`: `GHOSTTY_KITTY_PLACEMENT_LAYER_ALL`=`0`; `GHOSTTY_KITTY_PLACEMENT_LAYER_BELOW_BG`=`1`; `GHOSTTY_KITTY_PLACEMENT_LAYER_BELOW_TEXT`=`2`; `GHOSTTY_KITTY_PLACEMENT_LAYER_ABOVE_TEXT`=`3`; `GHOSTTY_KITTY_PLACEMENT_LAYER_MAX_VALUE`=`2147483647`.
- `GhosttyRenderStateCursorVisualStyle`: `GHOSTTY_RENDER_STATE_CURSOR_VISUAL_STYLE_BAR`=`0`; `GHOSTTY_RENDER_STATE_CURSOR_VISUAL_STYLE_BLOCK`=`1`; `GHOSTTY_RENDER_STATE_CURSOR_VISUAL_STYLE_UNDERLINE`=`2`; `GHOSTTY_RENDER_STATE_CURSOR_VISUAL_STYLE_BLOCK_HOLLOW`=`3`; `GHOSTTY_RENDER_STATE_CURSOR_VISUAL_STYLE_MAX_VALUE`=`2147483647`.
- `GhosttyRenderStateImageLayer`: `GHOSTTY_RENDER_STATE_IMAGE_LAYER_BELOW_BACKGROUND`=`0`; `GHOSTTY_RENDER_STATE_IMAGE_LAYER_BELOW_TEXT`=`1`; `GHOSTTY_RENDER_STATE_IMAGE_LAYER_ABOVE_TEXT`=`2`; `GHOSTTY_RENDER_STATE_IMAGE_LAYER_MAX_VALUE`=`2147483647`.
- `GhosttyTerminalCursorStyle`: `GHOSTTY_TERMINAL_CURSOR_STYLE_BAR`=`0`; `GHOSTTY_TERMINAL_CURSOR_STYLE_BLOCK`=`1`; `GHOSTTY_TERMINAL_CURSOR_STYLE_UNDERLINE`=`2`; `GHOSTTY_TERMINAL_CURSOR_STYLE_BLOCK_HOLLOW`=`3`; `GHOSTTY_TERMINAL_CURSOR_STYLE_MAX_VALUE`=`2147483647`.

### Existing enum groups with unchanged names and values

`GhosttyOptimizeMode`, `GhosttyColorScheme`, `GhosttyFocusEvent`, `GhosttyOptionAsAlt`, `GhosttyKeyAction`, `GhosttyKey`, `GhosttyKittyGraphicsData`, `GhosttyKittyGraphicsPlacementData`, `GhosttyKittyImageFormat`, `GhosttyKittyImageCompression`, `GhosttyModeReportState`, `GhosttyMouseShape`, `GhosttyMouseTrackingMode`, `GhosttyMouseFormat`, `GhosttyMouseAction`, `GhosttyMouseButton`, `GhosttyOscCommandType`, `GhosttyOscTerminator`, `GhosttyOscCommandData`, `GhosttyPasteSource`, `GhosttyPointTag`, `GhosttyRenderStateDirty`, `GhosttyRenderStateData`, `GhosttyImageProtocol`, `GhosttyRenderStateKittyPlacementKind`, `GhosttyRenderStateImageData`, `GhosttyRenderStateRowData`, `GhosttyRenderStateRowCellsData`, `GhosttyCellContentTag`, `GhosttyCellWide`, `GhosttyCellSemanticContent`, `GhosttyCellData`, `GhosttyRowSemanticPrompt`, `GhosttyRowData`, `GhosttySearchStatus`, `GhosttySearchScroll`, `GhosttySelectionOrder`, `GhosttySelectionAdjust`, `GhosttySelectionGestureBehavior`, `GhosttySelectionGestureAutoscroll`, `GhosttySelectionGestureEventType`, `GhosttySgrAttributeTag`, `GhosttySgrUnderline`, `GhosttySizeReportStyle`, `GhosttySnapshotDecoderProgressKind`, `GhosttySnapshotDecoderData`, `GhosttyStyleColorTag`, `GhosttySysLogLevel`, `GhosttyTerminalCompressionMode`, `GhosttyTerminalCompressionResult`, `GhosttyTerminalScreen`, `GhosttyTerminalBoundary`, `GhosttyTerminalStringKind`, `GhosttyTerminalStringIntroducer`, `GhosttyTerminalStringEnd`, `GhosttyTerminalUnknownSequenceTag`, `GhosttyClipboardLocation`, `GhosttyClipboardWriteResult`, `GhosttyClipboardReadResult`, `GhosttyTerminalProgressState`, `GhosttyProgramStatusState`, `GhosttyProgramStatusKind`, `GhosttySemanticPromptKind`, `GhosttySemanticPromptPromptKind`, `GhosttyTerminalResizeWindowTag`, `GhosttyFormatterFormat`.

`GhosttyKey` retains all 177 entries including sentinels; its new explicit assignments preserve the old implicit values. `GhosttyFormatterFormat` retains its values while moving to the common types header. The private extensions in section 5 are compared separately from the unmodified public headers.


## Appendix E. Complete public typedef and aggregate review

All 216 target public typedefs are listed, plus the eight removed typedefs. A named callback declaration can remain unchanged while an argument pointee changes layout. “No declaration change” therefore still requires the native checks for every used ABI boundary.

| Target typedef | Declaration review | Mentioned by current Terminal sources | Public header |
|---|---|---|---|
| `GhosttyAllocator` | No declaration change | Yes | `allocator.h` |
| `GhosttyAllocatorAllocFn` | Added | No | `allocator.h` |
| `GhosttyAllocatorFreeFn` | Added | No | `allocator.h` |
| `GhosttyAllocatorRemapFn` | Added | No | `allocator.h` |
| `GhosttyAllocatorResizeFn` | Added | No | `allocator.h` |
| `GhosttyAllocatorVtable` | Changed (see section 4 / enum inventory) | No | `allocator.h` |
| `GhosttyBuffer` | No declaration change | Yes | `types.h` |
| `GhosttyBuildInfo` | Changed (see section 4 / enum inventory) | No | `build_info.h` |
| `GhosttyCell` | No declaration change | Yes | `screen.h` |
| `GhosttyCellContentTag` | No declaration change | No | `screen.h` |
| `GhosttyCellData` | No declaration change | No | `screen.h` |
| `GhosttyCellSemanticContent` | No declaration change | No | `screen.h` |
| `GhosttyCellWide` | No declaration change | Yes | `screen.h` |
| `GhosttyCellsView` | No declaration change | No | `screen.h` |
| `GhosttyClipboardContent` | No declaration change | Yes | `terminal.h` |
| `GhosttyClipboardLocation` | No declaration change | Yes | `terminal.h` |
| `GhosttyClipboardRead` | No declaration change | No | `terminal.h` |
| `GhosttyClipboardReadReply` | No declaration change | No | `terminal.h` |
| `GhosttyClipboardReadReplyFn` | No declaration change | No | `terminal.h` |
| `GhosttyClipboardReadResult` | No declaration change | No | `terminal.h` |
| `GhosttyClipboardWrite` | No declaration change | Yes | `terminal.h` |
| `GhosttyClipboardWriteReply` | No declaration change | Yes | `terminal.h` |
| `GhosttyClipboardWriteReplyFn` | No declaration change | No | `terminal.h` |
| `GhosttyClipboardWriteResult` | No declaration change | Yes | `terminal.h` |
| `GhosttyCodepointBuffer` | Added | No | `types.h` |
| `GhosttyCodepoints` | No declaration change | No | `types.h` |
| `GhosttyColorPaletteIndex` | No declaration change | No | `color.h` |
| `GhosttyColorPaletteMask` | No declaration change | No | `color.h` |
| `GhosttyColorRgb` | No declaration change | Yes | `color.h` |
| `GhosttyColorScheme` | No declaration change | No | `device.h` |
| `GhosttyColorX11Entry` | No declaration change | No | `color.h` |
| `GhosttyCursorStyle` | Added | No | `types.h` |
| `GhosttyDeviceAttributes` | No declaration change | No | `device.h` |
| `GhosttyDeviceAttributesPrimary` | No declaration change | No | `device.h` |
| `GhosttyDeviceAttributesSecondary` | No declaration change | No | `device.h` |
| `GhosttyDeviceAttributesTertiary` | No declaration change | No | `device.h` |
| `GhosttyFocusEvent` | No declaration change | No | `focus.h` |
| `GhosttyFormatter` | No declaration change | Yes | `types.h` |
| `GhosttyFormatterExtras` | Added | No | `formatter.h` |
| `GhosttyFormatterFormat` | Text changed; enum values preserved | No | `types.h` |
| `GhosttyFormatterOption` | Added | No | `formatter.h` |
| `GhosttyGridRef` | Changed (see section 4 / enum inventory) | Yes | `grid_ref.h` |
| `GhosttyImageLayer` | Added | No | `types.h` |
| `GhosttyImageProtocol` | No declaration change | No | `render.h` |
| `GhosttyKey` | Text changed; enum values preserved | Yes | `key/event.h` |
| `GhosttyKeyAction` | No declaration change | Yes | `key/event.h` |
| `GhosttyKeyEncoder` | No declaration change | Yes | `key/encoder.h` |
| `GhosttyKeyEncoderOption` | Changed (see section 4 / enum inventory) | No | `key/encoder.h` |
| `GhosttyKeyEvent` | No declaration change | Yes | `key/event.h` |
| `GhosttyKittyGraphics` | No declaration change | Yes | `types.h` |
| `GhosttyKittyGraphicsData` | No declaration change | No | `kitty_graphics.h` |
| `GhosttyKittyGraphicsImage` | No declaration change | Yes | `types.h` |
| `GhosttyKittyGraphicsImageData` | Changed (see section 4 / enum inventory) | Yes | `kitty_graphics.h` |
| `GhosttyKittyGraphicsPlacementData` | No declaration change | No | `kitty_graphics.h` |
| `GhosttyKittyGraphicsPlacementIterator` | No declaration change | Yes | `types.h` |
| `GhosttyKittyGraphicsPlacementIteratorOption` | Changed (see section 4 / enum inventory) | No | `kitty_graphics.h` |
| `GhosttyKittyGraphicsPlacementRenderInfo` | No declaration change | Yes | `kitty_graphics.h` |
| `GhosttyKittyImageCompression` | No declaration change | Yes | `kitty_graphics.h` |
| `GhosttyKittyImageFormat` | No declaration change | Yes | `kitty_graphics.h` |
| `GhosttyKittyKeyFlags` | No declaration change | No | `key/encoder.h` |
| `GhosttyMimeReader` | No declaration change | No | `io.h` |
| `GhosttyMimeReaderFn` | No declaration change | No | `io.h` |
| `GhosttyMode` | No declaration change | Yes | `modes.h` |
| `GhosttyModeReportState` | No declaration change | No | `modes.h` |
| `GhosttyMods` | No declaration change | Yes | `key/event.h` |
| `GhosttyMouseAction` | No declaration change | Yes | `mouse/event.h` |
| `GhosttyMouseButton` | No declaration change | Yes | `mouse/event.h` |
| `GhosttyMouseEncoder` | No declaration change | Yes | `mouse/encoder.h` |
| `GhosttyMouseEncoderOption` | Changed (see section 4 / enum inventory) | No | `mouse/encoder.h` |
| `GhosttyMouseEncoderSize` | No declaration change | Yes | `mouse/encoder.h` |
| `GhosttyMouseEvent` | No declaration change | Yes | `mouse/event.h` |
| `GhosttyMouseFormat` | No declaration change | No | `mouse/encoder.h` |
| `GhosttyMousePosition` | No declaration change | Yes | `mouse/event.h` |
| `GhosttyMouseShape` | No declaration change | No | `mouse.h` |
| `GhosttyMouseTrackingMode` | No declaration change | No | `mouse/encoder.h` |
| `GhosttyOptimizeMode` | No declaration change | Yes | `build_info.h` |
| `GhosttyOptionAsAlt` | No declaration change | No | `key/encoder.h` |
| `GhosttyOscCommand` | No declaration change | No | `types.h` |
| `GhosttyOscCommandData` | No declaration change | No | `osc.h` |
| `GhosttyOscCommandType` | No declaration change | No | `osc.h` |
| `GhosttyOscOption` | Changed (see section 4 / enum inventory) | No | `osc.h` |
| `GhosttyOscParser` | No declaration change | No | `types.h` |
| `GhosttyOscTerminator` | No declaration change | No | `osc.h` |
| `GhosttyPaste` | No declaration change | No | `paste.h` |
| `GhosttyPasteSource` | No declaration change | No | `paste.h` |
| `GhosttyPoint` | No declaration change | Yes | `point.h` |
| `GhosttyPointCoordinate` | No declaration change | No | `point.h` |
| `GhosttyPointTag` | No declaration change | No | `point.h` |
| `GhosttyPointValue` | No declaration change | No | `point.h` |
| `GhosttyProgramStatusKind` | No declaration change | No | `terminal.h` |
| `GhosttyProgramStatusState` | No declaration change | No | `terminal.h` |
| `GhosttyReader` | No declaration change | No | `io.h` |
| `GhosttyReaderFn` | No declaration change | No | `io.h` |
| `GhosttyRenderState` | No declaration change | Yes | `types.h` |
| `GhosttyRenderStateColors` | No declaration change | No | `render.h` |
| `GhosttyRenderStateCursor` | Changed (see section 4 / enum inventory) | No | `render.h` |
| `GhosttyRenderStateData` | No declaration change | No | `render.h` |
| `GhosttyRenderStateDirty` | No declaration change | Yes | `render.h` |
| `GhosttyRenderStateImageData` | No declaration change | No | `render.h` |
| `GhosttyRenderStateImageIterator` | No declaration change | No | `types.h` |
| `GhosttyRenderStateKittyPlacementKind` | No declaration change | No | `render.h` |
| `GhosttyRenderStateOption` | Changed (see section 4 / enum inventory) | No | `render.h` |
| `GhosttyRenderStateOverscan` | No declaration change | No | `render.h` |
| `GhosttyRenderStateRowCells` | No declaration change | Yes | `types.h` |
| `GhosttyRenderStateRowCellsData` | No declaration change | No | `render.h` |
| `GhosttyRenderStateRowData` | No declaration change | No | `render.h` |
| `GhosttyRenderStateRowId` | No declaration change | No | `render.h` |
| `GhosttyRenderStateRowIterator` | No declaration change | Yes | `types.h` |
| `GhosttyRenderStateRowOption` | Changed (see section 4 / enum inventory) | No | `render.h` |
| `GhosttyRenderStateRowSelection` | No declaration change | No | `render.h` |
| `GhosttyResult` | Changed (see section 4 / enum inventory) | Yes | `types.h` |
| `GhosttyRow` | No declaration change | No | `screen.h` |
| `GhosttyRowData` | No declaration change | No | `screen.h` |
| `GhosttyRowSemanticPrompt` | No declaration change | No | `screen.h` |
| `GhosttySearch` | No declaration change | No | `types.h` |
| `GhosttySearchData` | Changed (see section 4 / enum inventory) | No | `search.h` |
| `GhosttySearchOption` | Changed (see section 4 / enum inventory) | No | `search.h` |
| `GhosttySearchScroll` | No declaration change | No | `search.h` |
| `GhosttySearchStatus` | No declaration change | No | `search.h` |
| `GhosttySelection` | Changed (see section 4 / enum inventory) | Yes | `selection.h` |
| `GhosttySelectionAdjust` | No declaration change | No | `selection.h` |
| `GhosttySelectionBuffer` | No declaration change | No | `selection.h` |
| `GhosttySelectionGesture` | No declaration change | No | `selection.h` |
| `GhosttySelectionGestureAutoscroll` | No declaration change | No | `selection.h` |
| `GhosttySelectionGestureBehavior` | No declaration change | No | `selection.h` |
| `GhosttySelectionGestureBehaviors` | No declaration change | No | `selection.h` |
| `GhosttySelectionGestureData` | Changed (see section 4 / enum inventory) | No | `selection.h` |
| `GhosttySelectionGestureEvent` | No declaration change | No | `selection.h` |
| `GhosttySelectionGestureEventOption` | Changed (see section 4 / enum inventory) | No | `selection.h` |
| `GhosttySelectionGestureEventType` | No declaration change | No | `selection.h` |
| `GhosttySelectionGestureGeometry` | No declaration change | No | `selection.h` |
| `GhosttySelectionOrder` | No declaration change | No | `selection.h` |
| `GhosttySemanticPromptKind` | No declaration change | No | `terminal.h` |
| `GhosttySemanticPromptPromptKind` | No declaration change | No | `terminal.h` |
| `GhosttySgrAttribute` | No declaration change | No | `sgr.h` |
| `GhosttySgrAttributeTag` | No declaration change | No | `sgr.h` |
| `GhosttySgrAttributeValue` | No declaration change | No | `sgr.h` |
| `GhosttySgrParser` | No declaration change | No | `types.h` |
| `GhosttySgrUnderline` | No declaration change | No | `sgr.h` |
| `GhosttySgrUnknown` | No declaration change | No | `sgr.h` |
| `GhosttySizeReportSize` | No declaration change | No | `size_report.h` |
| `GhosttySizeReportStyle` | No declaration change | No | `size_report.h` |
| `GhosttySnapshotDecoder` | No declaration change | No | `types.h` |
| `GhosttySnapshotDecoderData` | No declaration change | No | `snapshot.h` |
| `GhosttySnapshotDecoderOption` | Changed (see section 4 / enum inventory) | No | `snapshot.h` |
| `GhosttySnapshotDecoderProgressKind` | No declaration change | No | `snapshot.h` |
| `GhosttyString` | No declaration change | No | `types.h` |
| `GhosttyStyle` | Changed (see section 4 / enum inventory) | Yes | `style.h` |
| `GhosttyStyleColor` | Changed (see section 4 / enum inventory) | No | `style.h` |
| `GhosttyStyleColorTag` | No declaration change | No | `style.h` |
| `GhosttyStyleColorValue` | Changed (see section 4 / enum inventory) | No | `style.h` |
| `GhosttyStyleFlags` | Added | No | `style.h` |
| `GhosttyStyleId` | No declaration change | No | `style.h` |
| `GhosttySurfacePosition` | No declaration change | No | `types.h` |
| `GhosttySysDecodePngFn` | No declaration change | Yes | `sys.h` |
| `GhosttySysImage` | No declaration change | Yes | `sys.h` |
| `GhosttySysLogFn` | No declaration change | No | `sys.h` |
| `GhosttySysLogLevel` | No declaration change | No | `sys.h` |
| `GhosttySysOption` | Changed (see section 4 / enum inventory) | No | `sys.h` |
| `GhosttySysRandomSecureFn` | No declaration change | No | `sys.h` |
| `GhosttyTerminal` | No declaration change | Yes | `types.h` |
| `GhosttyTerminalBellFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalBoundary` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalClipboardReadFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalClipboardWriteFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalColorSchemeFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalCompressionMode` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalCompressionResult` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalData` | Changed (see section 4 / enum inventory) | No | `terminal.h` |
| `GhosttyTerminalDesktopNotification` | Changed (see section 4 / enum inventory) | No | `terminal.h` |
| `GhosttyTerminalDesktopNotificationFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalDeviceAttributesFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalEnquiryFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalMemoryUsage` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalModeConfig` | No declaration change | Yes | `terminal.h` |
| `GhosttyTerminalOption` | Changed (see section 4 / enum inventory) | No | `terminal.h` |
| `GhosttyTerminalProgramStatus` | Changed (see section 4 / enum inventory) | No | `terminal.h` |
| `GhosttyTerminalProgramStatusFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalProgressReport` | Changed (see section 4 / enum inventory) | No | `terminal.h` |
| `GhosttyTerminalProgressReportFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalProgressState` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalPwdChangedFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalRenderHoldFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalResetFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalResizeWindow` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalResizeWindowFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalResizeWindowGrid` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalResizeWindowTag` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalResizeWindowValue` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalScreen` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalScrollViewport` | No declaration change | Yes | `terminal.h` |
| `GhosttyTerminalScrollViewportTag` | Changed (see section 4 / enum inventory) | No | `terminal.h` |
| `GhosttyTerminalScrollViewportValue` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalScrollbar` | No declaration change | Yes | `terminal.h` |
| `GhosttyTerminalSelectLineOptions` | No declaration change | No | `selection.h` |
| `GhosttyTerminalSelectWordBetweenOptions` | No declaration change | No | `selection.h` |
| `GhosttyTerminalSelectWordOptions` | No declaration change | Yes | `selection.h` |
| `GhosttyTerminalSemanticPrompt` | Changed (see section 4 / enum inventory) | No | `terminal.h` |
| `GhosttyTerminalSemanticPromptFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalSizeFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalStringEnd` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalStringIntroducer` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalStringKind` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalTitleChangedFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalUnknownOscSequence` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalUnknownSequence` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalUnknownSequenceFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalUnknownSequenceTag` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalUnknownSequenceValue` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalUnknownStringSequence` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalWritePtyFn` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalWriteStop` | No declaration change | No | `terminal.h` |
| `GhosttyTerminalXtversionFn` | No declaration change | No | `terminal.h` |
| `GhosttyTrackedGridRef` | No declaration change | Yes | `types.h` |
| `GhosttyWriter` | No declaration change | No | `io.h` |
| `GhosttyWriterFn` | No declaration change | No | `io.h` |

Removed typedefs: `GhosttyFormatterScreenExtra`, `GhosttyFormatterTerminalExtra`, `GhosttyFormatterTerminalOptions`, `GhosttyKittyPlacementLayer`, `GhosttyRenderStateCursorVisualStyle`, `GhosttyRenderStateImageLayer`, `GhosttyTerminalSelectionFormatOptions`, `GhosttyTerminalCursorStyle`.

### E.1 Changed non-enum aggregate declarations

| Type | Current declaration | 1.0 declaration |
|---|---|---|
| `GhosttyAllocatorVtable` | `typedef struct { void* (*alloc)(void *ctx, size_t len, uint8_t alignment, uintptr_t ret_addr); bool (*resize)(void *ctx, void *memory, size_t memory_len, uint8_t alignment, size_t new_len, uintptr_t ret_addr); void* (*remap)(void *ctx, void *memory, size_t memory_len, uint8_t alignment, size_t new_len, uintptr_t ret_addr); void (*free)(void *ctx, void *memory, size_t memory_len, uint8_t alignment, uintptr_t ret_addr); } GhosttyAllocatorVtable;` | `typedef struct { GhosttyAllocatorAllocFn alloc; GhosttyAllocatorResizeFn resize; GhosttyAllocatorRemapFn remap; GhosttyAllocatorFreeFn free; void* reserved[4]; } GhosttyAllocatorVtable;` |
| `GhosttyGridRef` | `typedef struct { size_t size; void *node; uint16_t x; uint16_t y; } GhosttyGridRef;` | `typedef struct { void *node; uint16_t x; uint16_t y; } GhosttyGridRef;` |
| `GhosttyRenderStateCursor` | `typedef struct { size_t size; bool viewport_has_value; uint16_t viewport_x; uint16_t viewport_y; bool wide_tail; bool visible; bool blinking; bool password_input; GhosttyRenderStateCursorVisualStyle visual_style; } GhosttyRenderStateCursor;` | `typedef struct { size_t size; bool viewport_has_value; uint16_t viewport_x; uint16_t viewport_y; bool wide_tail; bool visible; bool blinking; bool password_input; GhosttyCursorStyle visual_style; } GhosttyRenderStateCursor;` |
| `GhosttySelection` | `typedef struct { size_t size; GhosttyGridRef start; GhosttyGridRef end; bool rectangle; } GhosttySelection;` | `typedef struct { GhosttyGridRef start; GhosttyGridRef end; bool rectangle; } GhosttySelection;` |
| `GhosttyStyleColorValue` | `typedef union { GhosttyColorPaletteIndex palette; GhosttyColorRgb rgb; uint64_t _padding; } GhosttyStyleColorValue;` | `typedef union { GhosttyColorPaletteIndex palette; GhosttyColorRgb rgb; } GhosttyStyleColorValue;` |
| `GhosttyStyleColor` | `typedef struct { GhosttyStyleColorTag tag; GhosttyStyleColorValue value; } GhosttyStyleColor;` | `typedef struct { uint8_t tag; GhosttyStyleColorValue value; } GhosttyStyleColor;` |
| `GhosttyStyle` | `typedef struct { size_t size; GhosttyStyleColor fg_color; GhosttyStyleColor bg_color; GhosttyStyleColor underline_color; bool bold; bool italic; bool faint; bool blink; bool inverse; bool invisible; bool strikethrough; bool overline; int underline; } GhosttyStyle;` | `typedef struct { GhosttyStyleColor fg_color; GhosttyStyleColor bg_color; GhosttyStyleColor underline_color; GhosttyStyleFlags flags; uint16_t reserved; } GhosttyStyle;` |
| `GhosttyTerminalDesktopNotification` | `typedef struct { size_t size; GhosttyString title; GhosttyString body; } GhosttyTerminalDesktopNotification;` | `typedef struct { GhosttyString title; GhosttyString body; } GhosttyTerminalDesktopNotification;` |
| `GhosttyTerminalProgressReport` | `typedef struct { size_t size; GhosttyTerminalProgressState state; int8_t progress; } GhosttyTerminalProgressReport;` | `typedef struct { GhosttyTerminalProgressState state; int8_t progress; } GhosttyTerminalProgressReport;` |
| `GhosttyTerminalProgramStatus` | `typedef struct { size_t size; GhosttyProgramStatusState state; GhosttyProgramStatusKind kind; int8_t progress; GhosttyString id; GhosttyString app; GhosttyString title; GhosttyString message; } GhosttyTerminalProgramStatus;` | `typedef struct { GhosttyProgramStatusState state; GhosttyProgramStatusKind kind; int8_t progress; GhosttyString id; GhosttyString app; GhosttyString title; GhosttyString message; } GhosttyTerminalProgramStatus;` |
| `GhosttyTerminalSemanticPrompt` | `typedef struct { size_t size; GhosttySemanticPromptKind kind; GhosttySemanticPromptPromptKind prompt_kind; bool has_exit_code; int32_t exit_code; GhosttyString command; GhosttyString error; } GhosttyTerminalSemanticPrompt;` | `typedef struct { GhosttySemanticPromptKind kind; GhosttySemanticPromptPromptKind prompt_kind; bool has_exit_code; int32_t exit_code; GhosttyString command; GhosttyString error; } GhosttyTerminalSemanticPrompt;` |

### E.2 New non-enum declarations

| Type | 1.0 declaration |
|---|---|
| `GhosttyAllocatorAllocFn` | `typedef void* (*GhosttyAllocatorAllocFn)(void *ctx, size_t len, uint8_t alignment, uintptr_t ret_addr);` |
| `GhosttyAllocatorResizeFn` | `typedef bool (*GhosttyAllocatorResizeFn)(void *ctx, void *memory, size_t memory_len, uint8_t alignment, size_t new_len, uintptr_t ret_addr);` |
| `GhosttyAllocatorRemapFn` | `typedef void* (*GhosttyAllocatorRemapFn)(void *ctx, void *memory, size_t memory_len, uint8_t alignment, size_t new_len, uintptr_t ret_addr);` |
| `GhosttyAllocatorFreeFn` | `typedef void (*GhosttyAllocatorFreeFn)(void *ctx, void *memory, size_t memory_len, uint8_t alignment, uintptr_t ret_addr);` |
| `GhosttyFormatterExtras` | `typedef uint32_t GhosttyFormatterExtras;` |
| `GhosttyStyleFlags` | `typedef uint16_t GhosttyStyleFlags;` |
| `GhosttyCodepointBuffer` | `typedef struct { uint32_t* ptr; size_t cap; size_t len; } GhosttyCodepointBuffer;` |

### E.3 Callback audit

All 27 existing named callback typedefs retain their normalized declaration text. Four named allocator callback typedefs are added. The complete callback-name set is:

`GhosttyAllocatorAllocFn`, `GhosttyAllocatorFreeFn`, `GhosttyAllocatorRemapFn`, `GhosttyAllocatorResizeFn`, `GhosttyClipboardReadReplyFn`, `GhosttyClipboardWriteReplyFn`, `GhosttyMimeReaderFn`, `GhosttyReaderFn`, `GhosttySysDecodePngFn`, `GhosttySysLogFn`, `GhosttySysRandomSecureFn`, `GhosttyTerminalBellFn`, `GhosttyTerminalClipboardReadFn`, `GhosttyTerminalClipboardWriteFn`, `GhosttyTerminalColorSchemeFn`, `GhosttyTerminalDesktopNotificationFn`, `GhosttyTerminalDeviceAttributesFn`, `GhosttyTerminalEnquiryFn`, `GhosttyTerminalProgramStatusFn`, `GhosttyTerminalProgressReportFn`, `GhosttyTerminalPwdChangedFn`, `GhosttyTerminalRenderHoldFn`, `GhosttyTerminalResetFn`, `GhosttyTerminalResizeWindowFn`, `GhosttyTerminalSemanticPromptFn`, `GhosttyTerminalSizeFn`, `GhosttyTerminalTitleChangedFn`, `GhosttyTerminalUnknownSequenceFn`, `GhosttyTerminalWritePtyFn`, `GhosttyTerminalXtversionFn`, `GhosttyWriterFn`.

Before admission, confirm callback pointees, no-throw behavior, calling conventions, synchronous reply obligations, userdata lifetime, reentrancy and unload barriers with real Windows calls. Default allocator vtable reserved slots and borrowed payload strings are part of that proof.


## Appendix F. Public macro changes

Existing macro replacements were matched by expansion, rather than guessed from their English names. Where macro values are unchanged, only the source name changes. New feature/style/formatter macros are not new exported functions.

| Removed macro | Same-expansion target macro (or explicit review) | Current Terminal source mention |
|---|---|---|
| `GHOSTTY_MODE_KAM` | `GHOSTTY_MODE_DISABLE_KEYBOARD` | No |
| `GHOSTTY_MODE_SRM` | `GHOSTTY_MODE_SEND_RECEIVE_MODE` | No |
| `GHOSTTY_MODE_DECCKM` | `GHOSTTY_MODE_CURSOR_KEYS` | Yes |
| `GHOSTTY_MODE_X10_MOUSE` | `GHOSTTY_MODE_MOUSE_EVENT_X10` | No |
| `GHOSTTY_MODE_LEFT_RIGHT_MARGIN` | `GHOSTTY_MODE_ENABLE_LEFT_AND_RIGHT_MARGIN` | No |
| `GHOSTTY_MODE_NORMAL_MOUSE` | `GHOSTTY_MODE_MOUSE_EVENT_NORMAL` | Yes |
| `GHOSTTY_MODE_BUTTON_MOUSE` | `GHOSTTY_MODE_MOUSE_EVENT_BUTTON` | No |
| `GHOSTTY_MODE_ANY_MOUSE` | `GHOSTTY_MODE_MOUSE_EVENT_ANY` | No |
| `GHOSTTY_MODE_UTF8_MOUSE` | `GHOSTTY_MODE_MOUSE_FORMAT_UTF8` | No |
| `GHOSTTY_MODE_SGR_MOUSE` | `GHOSTTY_MODE_MOUSE_FORMAT_SGR` | Yes |
| `GHOSTTY_MODE_ALT_SCROLL` | `GHOSTTY_MODE_MOUSE_ALTERNATE_SCROLL` | No |
| `GHOSTTY_MODE_URXVT_MOUSE` | `GHOSTTY_MODE_MOUSE_FORMAT_URXVT` | No |
| `GHOSTTY_MODE_SGR_PIXELS_MOUSE` | `GHOSTTY_MODE_MOUSE_FORMAT_SGR_PIXELS` | No |
| `GHOSTTY_MODE_NUMLOCK_KEYPAD` | `GHOSTTY_MODE_IGNORE_KEYPAD_WITH_NUMLOCK` | No |
| `GHOSTTY_MODE_ALT_SENDS_ESC` | `GHOSTTY_MODE_ALT_SENDS_ESCAPE` | No |
| `GHOSTTY_MODE_REVERSE_WRAP_EXT` | `GHOSTTY_MODE_REVERSE_WRAP_EXTENDED` | No |
| `GHOSTTY_MODE_ALT_SCREEN_SAVE` | `GHOSTTY_MODE_ALT_SCREEN_SAVE_CURSOR_CLEAR_ENTER` | Yes |
| `GHOSTTY_MODE_SYNC_OUTPUT` | `GHOSTTY_MODE_SYNCHRONIZED_OUTPUT` | No |
| `GHOSTTY_MODE_COLOR_SCHEME_REPORT` | `GHOSTTY_MODE_REPORT_COLOR_SCHEME` | No |
| `GHOSTTY_MODE_VISIBILITY_REPORT` | `GHOSTTY_MODE_REPORT_VISIBILITY` | No |
| `GHOSTTY_MODE_IN_BAND_RESIZE` | `GHOSTTY_MODE_IN_BAND_SIZE_REPORTS` | No |
| `GHOSTTY_MODE_PASTE_EVENTS` | `GHOSTTY_MODE_KITTY_PASTE_EVENTS` | No |

Added macros not already accounted for by the rename table:

- `GHOSTTY_FORMATTER_EXTRA_PALETTE`: `(1u << 0)`
- `GHOSTTY_FORMATTER_EXTRA_MODES`: `(1u << 1)`
- `GHOSTTY_FORMATTER_EXTRA_SCROLLING_REGION`: `(1u << 2)`
- `GHOSTTY_FORMATTER_EXTRA_TABSTOPS`: `(1u << 3)`
- `GHOSTTY_FORMATTER_EXTRA_PWD`: `(1u << 4)`
- `GHOSTTY_FORMATTER_EXTRA_KEYBOARD`: `(1u << 5)`
- `GHOSTTY_FORMATTER_EXTRA_CURSOR`: `(1u << 6)`
- `GHOSTTY_FORMATTER_EXTRA_STYLE`: `(1u << 7)`
- `GHOSTTY_FORMATTER_EXTRA_HYPERLINK`: `(1u << 8)`
- `GHOSTTY_FORMATTER_EXTRA_PROTECTION`: `(1u << 9)`
- `GHOSTTY_FORMATTER_EXTRA_KITTY_KEYBOARD`: `(1u << 10)`
- `GHOSTTY_FORMATTER_EXTRA_CHARSETS`: `(1u << 11)`
- `GHOSTTY_FORMATTER_EXTRAS_NONE`: `0u`
- `GHOSTTY_FORMATTER_EXTRAS_ALL`: `0xFFFu`
- `GHOSTTY_FORMATTER_EXTRAS_DEFAULT`: `(GHOSTTY_FORMATTER_EXTRA_PALETTE \| GHOSTTY_FORMATTER_EXTRA_STYLE \| GHOSTTY_FORMATTER_EXTRA_HYPERLINK)`
- `GHOSTTY_STYLE_FLAG_BOLD`: `((GhosttyStyleFlags)(1u << 0))`
- `GHOSTTY_STYLE_FLAG_ITALIC`: `((GhosttyStyleFlags)(1u << 1))`
- `GHOSTTY_STYLE_FLAG_FAINT`: `((GhosttyStyleFlags)(1u << 2))`
- `GHOSTTY_STYLE_FLAG_BLINK`: `((GhosttyStyleFlags)(1u << 3))`
- `GHOSTTY_STYLE_FLAG_INVERSE`: `((GhosttyStyleFlags)(1u << 4))`
- `GHOSTTY_STYLE_FLAG_INVISIBLE`: `((GhosttyStyleFlags)(1u << 5))`
- `GHOSTTY_STYLE_FLAG_STRIKETHROUGH`: `((GhosttyStyleFlags)(1u << 6))`
- `GHOSTTY_STYLE_FLAG_OVERLINE`: `((GhosttyStyleFlags)(1u << 7))`
- `GHOSTTY_STYLE_UNDERLINE_SHIFT`: `8`
- `GHOSTTY_STYLE_UNDERLINE_MASK`: `((GhosttyStyleFlags)(0x7u << GHOSTTY_STYLE_UNDERLINE_SHIFT))`
- `GHOSTTY_STYLE_UNDERLINE`: `(style) ((int)(((style).flags & GHOSTTY_STYLE_UNDERLINE_MASK) >> GHOSTTY_STYLE_UNDERLINE_SHIFT))`
- `GHOSTTY_DEPRECATED`: `(msg)`
- `GHOSTTY_IMAGE_LAYER_MASK_BELOW_BACKGROUND`: `(1u << GHOSTTY_IMAGE_LAYER_BELOW_BACKGROUND)`
- `GHOSTTY_IMAGE_LAYER_MASK_BELOW_TEXT`: `(1u << GHOSTTY_IMAGE_LAYER_BELOW_TEXT)`
- `GHOSTTY_IMAGE_LAYER_MASK_ABOVE_TEXT`: `(1u << GHOSTTY_IMAGE_LAYER_ABOVE_TEXT)`
- `GHOSTTY_VT_VERSION_H`: `(header guard)`
- `GHOSTTY_VT_VERSION_MAJOR`: `1`
- `GHOSTTY_VT_VERSION_MINOR`: `0`
- `GHOSTTY_VT_VERSION_PATCH`: `2`
- `GHOSTTY_VT_VERSION`: `"1.0.2"`
- `GHOSTTY_VT_VERSION_AT_LEAST`: `(maj, min, pat) (GHOSTTY_VT_VERSION_MAJOR > (maj) \|\| (GHOSTTY_VT_VERSION_MAJOR == (maj) && (GHOSTTY_VT_VERSION_MINOR > (min) \|\| (GHOSTTY_VT_VERSION_MINOR == (min) && GHOSTTY_VT_VERSION_PATCH >= (pat)))))`

`GHOSTTY_ENUM_TYPED` changes its conditional definition branches: the old header also used fixed-enum extensions in older Clang/GCC C modes, while 1.0 keeps fixed `int` enums for C++11+/supported MSVC C++ and C23, and uses the fallback in older C modes. The MSVC C++ branch is unchanged. All other surviving macro names retain their normalized definitions in this comparison. Check all conditional definitions, not just the final `#define` seen for a name; MSVC C/C++ header probes and enum layout checks remain required.

The new `GHOSTTY_DEPRECATED(msg)` has compiler-dependent definitions: MSVC uses
`__declspec(deprecated(msg))`, GCC/Clang use `__attribute__((deprecated(msg)))`,
and only the fallback is empty. The list above shows that fallback; it is not
permission to suppress deprecation diagnostics in this consumer.


## Appendix G. Complete header coverage

Every current header is represented: 35 current headers, 36 target headers, and no removed header. The five Wasm declarations are excluded from the native function baseline, not silently omitted from header review.

| Public header | Current / target declared functions | Target source |
|---|---:|---|
| `include/ghostty/vt.h` | 0 / 0 | [vt.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt.h) |
| `include/ghostty/vt/allocator.h` | 2 / 2 | [vt/allocator.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/allocator.h) |
| `include/ghostty/vt/build_info.h` | 1 / 2 | [vt/build_info.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/build_info.h) |
| `include/ghostty/vt/color.h` | 11 / 11 | [vt/color.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/color.h) |
| `include/ghostty/vt/color_scheme.h` | 1 / 1 | [vt/color_scheme.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/color_scheme.h) |
| `include/ghostty/vt/device.h` | 0 / 0 | [vt/device.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/device.h) |
| `include/ghostty/vt/focus.h` | 1 / 1 | [vt/focus.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/focus.h) |
| `include/ghostty/vt/formatter.h` | 5 / 7 | [vt/formatter.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/formatter.h) |
| `include/ghostty/vt/grid_ref.h` | 5 / 5 | [vt/grid_ref.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/grid_ref.h) |
| `include/ghostty/vt/grid_ref_tracked.h` | 5 / 5 | [vt/grid_ref_tracked.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/grid_ref_tracked.h) |
| `include/ghostty/vt/io.h` | 0 / 0 | [vt/io.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/io.h) |
| `include/ghostty/vt/key.h` | 0 / 0 | [vt/key.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/key.h) |
| `include/ghostty/vt/key/encoder.h` | 5 / 5 | [vt/key/encoder.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/key/encoder.h) |
| `include/ghostty/vt/key/event.h` | 16 / 16 | [vt/key/event.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/key/event.h) |
| `include/ghostty/vt/kitty_graphics.h` | 17 / 17 | [vt/kitty_graphics.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/kitty_graphics.h) |
| `include/ghostty/vt/modes.h` | 1 / 1 | [vt/modes.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/modes.h) |
| `include/ghostty/vt/mouse.h` | 0 / 0 | [vt/mouse.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/mouse.h) |
| `include/ghostty/vt/mouse/encoder.h` | 6 / 6 | [vt/mouse/encoder.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/mouse/encoder.h) |
| `include/ghostty/vt/mouse/event.h` | 11 / 11 | [vt/mouse/event.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/mouse/event.h) |
| `include/ghostty/vt/osc.h` | 8 / 8 | [vt/osc.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/osc.h) |
| `include/ghostty/vt/paste.h` | 3 / 3 | [vt/paste.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/paste.h) |
| `include/ghostty/vt/point.h` | 0 / 0 | [vt/point.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/point.h) |
| `include/ghostty/vt/render.h` | 27 / 27 | [vt/render.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/render.h) |
| `include/ghostty/vt/screen.h` | 4 / 4 | [vt/screen.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/screen.h) |
| `include/ghostty/vt/search.h` | 8 / 10 | [vt/search.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/search.h) |
| `include/ghostty/vt/selection.h` | 21 / 19 | [vt/selection.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/selection.h) |
| `include/ghostty/vt/sgr.h` | 9 / 9 | [vt/sgr.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/sgr.h) |
| `include/ghostty/vt/size_report.h` | 1 / 1 | [vt/size_report.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/size_report.h) |
| `include/ghostty/vt/snapshot.h` | 12 / 12 | [vt/snapshot.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/snapshot.h) |
| `include/ghostty/vt/style.h` | 2 / 2 | [vt/style.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/style.h) |
| `include/ghostty/vt/sys.h` | 2 / 2 | [vt/sys.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/sys.h) |
| `include/ghostty/vt/terminal.h` | 18 / 18 | [vt/terminal.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/terminal.h) |
| `include/ghostty/vt/types.h` | 1 / 2 | [vt/types.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/types.h) |
| `include/ghostty/vt/unicode.h` | 2 / 2 | [vt/unicode.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/unicode.h) |
| `include/ghostty/vt/version.h` | 0 / 0 | [vt/version.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/version.h) |
| `include/ghostty/vt/wasm.h` | 5 / 5 | [vt/wasm.h](https://github.com/ghostty-org/ghostty/blob/573c4a21e02311ae87844af26b6a7a179f82858e/include/ghostty/vt/wasm.h) |

## Appendix H. Option and data selector adoption

Every target `*Option`, `*Data`, and build-info enum is covered. The source-mention column includes production code and test-enabled diagnostics in `Plugins/Terminal`; it is an inventory lead, not proof that a callback is registered or that all behavior behind a selector is supported. Section 7 distinguishes current host behavior from extension proposals. A missing mention does not mean the engine does not use a feature internally. The all-values sentinel is excluded because it is not a usable selector.

Storage annotations reproduce the candidate type contract, not a standalone calling example: enum-keyed setters/getters still take an address of the documented value (or the documented function-pointer form), and iterator-population getters require an initialized owned handle. Check null/reset behavior, borrowed lifetimes, storage type and alignment in the owning header and Zig binding. Batches that stop at the first error expose only the initialized output prefix through `out_written`.

### GhosttyBuildInfo

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_BUILD_INFO_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_BUILD_INFO_SIMD` | `1` | `Output type: bool *` | Referenced (`TerminalRuntimeLoader.cpp`) |
| `GHOSTTY_BUILD_INFO_KITTY_GRAPHICS` | `2` | `Output type: bool *` | Referenced (`TerminalRuntimeLoader.cpp`) |
| `GHOSTTY_BUILD_INFO_TMUX_CONTROL_MODE` | `3` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_OPTIMIZE` | `4` | `Output type: GhosttyOptimizeMode *` | Referenced (`TerminalRuntimeLoader.cpp`) |
| `GHOSTTY_BUILD_INFO_VERSION_STRING` | `5` | `Output type: GhosttyString *` | Not referenced |
| `GHOSTTY_BUILD_INFO_VERSION_MAJOR` | `6` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_BUILD_INFO_VERSION_MINOR` | `7` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_BUILD_INFO_VERSION_PATCH` | `8` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_BUILD_INFO_VERSION_PRE` | `9` | `Output type: GhosttyString *` | Not referenced |
| `GHOSTTY_BUILD_INFO_VERSION_BUILD` | `10` | `Output type: GhosttyString *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_SNAPSHOT` | `11` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_FORMATTER` | `12` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_SELECTION` | `13` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_SEARCH` | `14` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_RENDER_STATE` | `15` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_INPUT_ENCODE` | `16` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_COLOR` | `17` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_GRID_INTROSPECTION` | `18` | `Output type: bool *` | Not referenced |
| `GHOSTTY_BUILD_INFO_FEATURE_GLYPH_PROTOCOL` | `19` | `Output type: bool *` | Not referenced |

### GhosttyFormatterOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_FORMATTER_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_FORMATTER_OPT_EMIT` | `1` | `Value type: GhosttyFormatterFormat` | Not referenced |
| `GHOSTTY_FORMATTER_OPT_UNWRAP` | `2` | `Value type: bool` | Not referenced |
| `GHOSTTY_FORMATTER_OPT_TRIM` | `3` | `Value type: bool` | Not referenced |
| `GHOSTTY_FORMATTER_OPT_SELECTION` | `4` | `Value type: GhosttySelection` | Not referenced |
| `GHOSTTY_FORMATTER_OPT_EXTRAS` | `5` | `Value type: GhosttyFormatterExtras` | Not referenced |

### GhosttyKeyEncoderOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_KEY_ENCODER_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_KEY_ENCODER_OPT_CURSOR_KEY_APPLICATION` | `1` | `Value type: bool` | Not referenced |
| `GHOSTTY_KEY_ENCODER_OPT_KEYPAD_KEY_APPLICATION` | `2` | `Value type: bool` | Not referenced |
| `GHOSTTY_KEY_ENCODER_OPT_IGNORE_KEYPAD_WITH_NUMLOCK` | `3` | `Value type: bool` | Not referenced |
| `GHOSTTY_KEY_ENCODER_OPT_ALT_ESC_PREFIX` | `4` | `Value type: bool` | Not referenced |
| `GHOSTTY_KEY_ENCODER_OPT_MODIFY_OTHER_KEYS_STATE_2` | `5` | `Value type: bool` | Not referenced |
| `GHOSTTY_KEY_ENCODER_OPT_KITTY_FLAGS` | `6` | `Value type: GhosttyKittyKeyFlags bitmask` | Not referenced |
| `GHOSTTY_KEY_ENCODER_OPT_MACOS_OPTION_AS_ALT` | `7` | `Value type: GhosttyOptionAsAlt` | Not referenced |
| `GHOSTTY_KEY_ENCODER_OPT_BACKARROW_KEY_MODE` | `8` | `Value type: bool` | Not referenced |

### GhosttyKittyGraphicsData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_KITTY_GRAPHICS_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_DATA_PLACEMENT_ITERATOR` | `1` | `Output type: GhosttyKittyGraphicsPlacementIterator *` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_DATA_GENERATION` | `2` | `Output type: uint64_t *` | Referenced (`TerminalVt.cpp`) |

### GhosttyKittyGraphicsPlacementData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_IMAGE_ID` | `1` | `Output type: uint32_t *` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_PLACEMENT_ID` | `2` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_IS_VIRTUAL` | `3` | `Output type: bool *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_X_OFFSET` | `4` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_Y_OFFSET` | `5` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_SOURCE_X` | `6` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_SOURCE_Y` | `7` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_SOURCE_WIDTH` | `8` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_SOURCE_HEIGHT` | `9` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_COLUMNS` | `10` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_ROWS` | `11` | `Output type: uint32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`) |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_DATA_Z` | `12` | `Output type: int32_t *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |

### GhosttyKittyGraphicsPlacementIteratorOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_ITERATOR_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_PLACEMENT_ITERATOR_OPT_LAYER` | `1` | `Input type: const uint32_t *` | Not referenced |

### GhosttyKittyGraphicsImageData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_ID` | `1` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_NUMBER` | `2` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_WIDTH` | `3` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_HEIGHT` | `4` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_FORMAT` | `5` | `Output type: GhosttyKittyImageFormat *` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_COMPRESSION` | `6` | `Output type: GhosttyKittyImageCompression *` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_PIXELS` | `7` | `Output type: GhosttyString *` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_EXPECTED_LEN` | `8` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_KITTY_GRAPHICS_IMAGE_DATA_GENERATION` | `9` | `Output type: uint64_t *` | Not referenced |

### GhosttyMouseEncoderOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_MOUSE_ENCODER_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_MOUSE_ENCODER_OPT_EVENT` | `1` | `Value type: GhosttyMouseTrackingMode` | Not referenced |
| `GHOSTTY_MOUSE_ENCODER_OPT_FORMAT` | `2` | `Value type: GhosttyMouseFormat` | Not referenced |
| `GHOSTTY_MOUSE_ENCODER_OPT_SIZE` | `3` | `Value type: GhosttyMouseEncoderSize` | Referenced (`Terminal.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_MOUSE_ENCODER_OPT_ANY_BUTTON_PRESSED` | `4` | `Value type: bool` | Referenced (`Terminal.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_MOUSE_ENCODER_OPT_TRACK_LAST_CELL` | `5` | `Value type: bool` | Not referenced |

### GhosttyOscOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_OSC_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_OSC_OPT_UNKNOWN_MAX_BYTES` | `1` | `Input type: size_t*` | Not referenced |

### GhosttyOscCommandData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_OSC_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_OSC_DATA_CHANGE_WINDOW_TITLE_STR` | `1` | `Output type: GhosttyString *` | Not referenced |
| `GHOSTTY_OSC_DATA_UNKNOWN_CONTENT` | `2` | `Output type: GhosttyString * Lifetime: Valid until the next call to any ghostty_osc_* function with the same parser instance` | Not referenced |
| `GHOSTTY_OSC_DATA_UNKNOWN_TRUNCATED` | `3` | `Output type: bool *` | Not referenced |
| `GHOSTTY_OSC_DATA_UNKNOWN_TERMINATOR` | `4` | `Output type: GhosttyOscTerminator *` | Not referenced |

### GhosttyRenderStateData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_RENDER_STATE_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_COLS` | `1` | `Storage type: uint16_t` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_DATA_ROWS` | `2` | `Storage type: uint16_t` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_DATA_DIRTY` | `3` | `Storage type: GhosttyRenderStateDirty` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_ROW_ITERATOR` | `4` | `Storage type: GhosttyRenderStateRowIterator` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_DATA_COLOR_BACKGROUND` | `5` | `Storage type: GhosttyColorRgb` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_COLOR_FOREGROUND` | `6` | `Storage type: GhosttyColorRgb` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_COLOR_CURSOR` | `7` | `Storage type: GhosttyColorRgb` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_COLOR_CURSOR_HAS_VALUE` | `8` | `Storage type: bool` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_COLOR_PALETTE` | `9` | `Storage type: GhosttyColorRgb[256]` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR_VISUAL_STYLE` | `10` | `Storage type: GhosttyCursorStyle` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR_VISIBLE` | `11` | `Storage type: bool` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR_BLINKING` | `12` | `Storage type: bool` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR_PASSWORD_INPUT` | `13` | `Storage type: bool` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_HAS_VALUE` | `14` | `Storage type: bool` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_X` | `15` | `Storage type: uint16_t` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_Y` | `16` | `Storage type: uint16_t` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR_VIEWPORT_WIDE_TAIL` | `17` | `Storage type: bool` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_CURSOR` | `18` | `Storage type: GhosttyRenderStateCursor` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_COLORS` | `19` | `Storage type: GhosttyRenderStateColors` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_OVERSCAN` | `20` | `Storage type: GhosttyRenderStateOverscan` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_OVERSCAN_REQUEST` | `21` | `Storage type: GhosttyRenderStateOverscan` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_IMAGE_ITERATOR` | `22` | `Input/output: GhosttyRenderStateImageIterator * (existing owned handle required)` | Not referenced |
| `GHOSTTY_RENDER_STATE_DATA_IMAGE_PLACEMENTS_GENERATION` | `23` | `Storage type: uint64_t` | Not referenced |

### GhosttyRenderStateOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_RENDER_STATE_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_RENDER_STATE_OPT_DIRTY` | `1` | `Storage type: GhosttyRenderStateDirty` | Not referenced |
| `GHOSTTY_RENDER_STATE_OPT_OVERSCAN` | `2` | `Storage type: GhosttyRenderStateOverscan` | Not referenced |

### GhosttyRenderStateImageData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_PROTOCOL` | `1` | `Storage type: GhosttyImageProtocol` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_IMAGE_ID` | `2` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_IMAGE_GENERATION` | `3` | `Storage type: uint64_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_LAYER` | `4` | `Storage type: GhosttyImageLayer` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_Z` | `5` | `Storage type: int32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_VIEWPORT_COL` | `6` | `Storage type: int32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_VIEWPORT_ROW` | `7` | `Storage type: int32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_GRID_COLS` | `8` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_GRID_ROWS` | `9` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_CELL_OFFSET_X` | `10` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_CELL_OFFSET_Y` | `11` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_PIXEL_WIDTH` | `12` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_PIXEL_HEIGHT` | `13` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_SOURCE_X` | `14` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_SOURCE_Y` | `15` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_SOURCE_WIDTH` | `16` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_SOURCE_HEIGHT` | `17` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_KITTY_PLACEMENT_ID` | `18` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_IMAGE_DATA_KITTY_KIND` | `19` | `Storage type: GhosttyRenderStateKittyPlacementKind` | Not referenced |

### GhosttyRenderStateRowData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_RENDER_STATE_ROW_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_DATA_DIRTY` | `1` | `Storage type: bool` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_DATA_RAW` | `2` | `Storage type: GhosttyRow` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_DATA_CELLS` | `3` | `Storage type: GhosttyRenderStateRowCells` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_ROW_DATA_SELECTION` | `4` | `Storage type: GhosttyRenderStateRowSelection` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_DATA_CELLS_RAW` | `5` | `Storage type: GhosttyCellsView` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_DATA_VIEWPORT_Y` | `6` | `Storage type: int32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_DATA_ID` | `7` | `Storage type: GhosttyRenderStateRowId` | Not referenced |

### GhosttyRenderStateRowOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_RENDER_STATE_ROW_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_OPT_DIRTY` | `1` | `Storage type: bool` | Not referenced |

### GhosttyRenderStateRowCellsData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_RAW` | `1` | `Storage type: GhosttyCell` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_STYLE` | `2` | `Storage type: GhosttyStyle` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_GRAPHEMES_LEN` | `3` | `Storage type: uint32_t` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_GRAPHEMES_BUF` | `4` | `Storage type: GhosttyCodepointBuffer` | Not referenced |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_BG_COLOR` | `5` | `Storage type: GhosttyColorRgb` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_FG_COLOR` | `6` | `Storage type: GhosttyColorRgb` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_SELECTED` | `7` | `Storage type: bool` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_HAS_STYLING` | `8` | `Storage type: bool` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_RENDER_STATE_ROW_CELLS_DATA_GRAPHEMES_UTF8` | `9` | `Storage type: GhosttyBuffer` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |

### GhosttyCellData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_CELL_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_CELL_DATA_CODEPOINT` | `1` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_CELL_DATA_CONTENT_TAG` | `2` | `Output type: GhosttyCellContentTag *` | Not referenced |
| `GHOSTTY_CELL_DATA_WIDE` | `3` | `Output type: GhosttyCellWide *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_CELL_DATA_HAS_TEXT` | `4` | `Output type: bool *` | Not referenced |
| `GHOSTTY_CELL_DATA_HAS_STYLING` | `5` | `Output type: bool *` | Not referenced |
| `GHOSTTY_CELL_DATA_STYLE_ID` | `6` | `Output type: GhosttyStyleId * (uint16_t *)` | Not referenced |
| `GHOSTTY_CELL_DATA_HAS_HYPERLINK` | `7` | `Output type: bool *` | Referenced (`Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_CELL_DATA_PROTECTED` | `8` | `Output type: bool *` | Not referenced |
| `GHOSTTY_CELL_DATA_SEMANTIC_CONTENT` | `9` | `Output type: GhosttyCellSemanticContent *` | Not referenced |
| `GHOSTTY_CELL_DATA_COLOR_PALETTE` | `10` | `Output type: GhosttyColorPaletteIndex *` | Not referenced |
| `GHOSTTY_CELL_DATA_COLOR_RGB` | `11` | `Output type: GhosttyColorRgb *` | Not referenced |

### GhosttyRowData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_ROW_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_ROW_DATA_WRAP` | `1` | `Output type: bool *` | Not referenced |
| `GHOSTTY_ROW_DATA_WRAP_CONTINUATION` | `2` | `Output type: bool *` | Not referenced |
| `GHOSTTY_ROW_DATA_GRAPHEME` | `3` | `Output type: bool *` | Not referenced |
| `GHOSTTY_ROW_DATA_STYLED` | `4` | `Output type: bool *` | Not referenced |
| `GHOSTTY_ROW_DATA_HYPERLINK` | `5` | `Output type: bool *` | Not referenced |
| `GHOSTTY_ROW_DATA_SEMANTIC_PROMPT` | `6` | `Output type: GhosttyRowSemanticPrompt *` | Not referenced |
| `GHOSTTY_ROW_DATA_KITTY_VIRTUAL_PLACEHOLDER` | `7` | `Output type: bool *` | Not referenced |
| `GHOSTTY_ROW_DATA_DIRTY` | `8` | `Output type: bool *` | Not referenced |

### GhosttySearchData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_SEARCH_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_SEARCH_DATA_STATUS` | `1` | `Storage type: GhosttySearchStatus*` | Not referenced |
| `GHOSTTY_SEARCH_DATA_NEEDLE` | `2` | `Storage type: GhosttyString*` | Not referenced |
| `GHOSTTY_SEARCH_DATA_TOTAL_MATCHES` | `3` | `Storage type: size_t*` | Not referenced |
| `GHOSTTY_SEARCH_DATA_SELECTED_INDEX` | `4` | `Storage type: size_t*` | Not referenced |
| `GHOSTTY_SEARCH_DATA_SELECTED_MATCH` | `5` | `Storage type: GhosttySelection*` | Not referenced |
| `GHOSTTY_SEARCH_DATA_MATCHES` | `6` | `Storage type: GhosttySelectionBuffer*` | Not referenced |
| `GHOSTTY_SEARCH_DATA_VIEWPORT_MATCHES` | `7` | `Storage type: GhosttySelectionBuffer*` | Not referenced |
| `GHOSTTY_SEARCH_DATA_SELECT_SCROLL` | `8` | `Storage type: GhosttySearchScroll*` | Not referenced |

### GhosttySearchOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_SEARCH_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_SEARCH_OPT_NEEDLE` | `1` | `Storage type: const GhosttyString*` | Not referenced |
| `GHOSTTY_SEARCH_OPT_SELECT_SCROLL` | `4` | `Storage type: const GhosttySearchScroll*` | Not referenced |

### GhosttySelectionGestureData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_SELECTION_GESTURE_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_DATA_CLICK_COUNT` | `1` | `Storage type: uint8_t*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_DATA_DRAGGED` | `2` | `Storage type: bool*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_DATA_AUTOSCROLL` | `3` | `Storage type: GhosttySelectionGestureAutoscroll*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_DATA_BEHAVIOR` | `4` | `Storage type: GhosttySelectionGestureBehavior*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_DATA_ANCHOR` | `5` | `Storage type: GhosttyGridRef*` | Not referenced |

### GhosttySelectionGestureEventOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_REF` | `1` | `Storage type: GhosttyGridRef*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_POSITION` | `2` | `Storage type: GhosttySurfacePosition*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_REPEAT_DISTANCE` | `3` | `Storage type: double*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_TIME_NS` | `4` | `Storage type: uint64_t*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_REPEAT_INTERVAL_NS` | `5` | `Storage type: uint64_t*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_WORD_BOUNDARY_CODEPOINTS` | `6` | `Storage type: GhosttyCodepoints*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_BEHAVIORS` | `7` | `Storage type: GhosttySelectionGestureBehaviors*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_RECTANGLE` | `8` | `Storage type: bool*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_GEOMETRY` | `9` | `Storage type: GhosttySelectionGestureGeometry*` | Not referenced |
| `GHOSTTY_SELECTION_GESTURE_EVENT_OPT_VIEWPORT` | `10` | `Storage type: GhosttyPointCoordinate*` | Not referenced |

### GhosttySnapshotDecoderOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_SNAPSHOT_DECODER_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_OPT_MAX_CONTINUATION_BYTES` | `1` | `Input type: size_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_OPT_RETAIN_CONTINUATION` | `2` | `Input type: bool *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_OPT_COMPRESS_HISTORY` | `3` | `Input type: bool *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_OPT_KITTY_IMAGE_STORAGE_LIMIT` | `4` | `Input type: uint64_t *` | Not referenced |

### GhosttySnapshotDecoderData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_SNAPSHOT_DECODER_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_MAX_CONTINUATION_BYTES` | `1` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_SOURCE_OFFSET` | `2` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_HISTORY_ROWS_PRIMARY` | `3` | `Output type: uint64_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_HISTORY_ROWS_ALTERNATE` | `4` | `Output type: uint64_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_PROGRESS_SCREEN` | `5` | `Output type: GhosttyTerminalScreen *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_PROGRESS_ROWS` | `6` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_PROGRESS_REMAINING` | `7` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_RETAIN_CONTINUATION` | `8` | `Output type: bool *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_COMPRESS_HISTORY` | `9` | `Output type: bool *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_KITTY_IMAGE_STORAGE_LIMIT` | `10` | `Output type: uint64_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_PROGRESS_KIND` | `11` | `Output type: GhosttySnapshotDecoderProgressKind *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_PROGRESS_IMAGE_ID` | `12` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_PROGRESS_IMAGE_FRAME` | `13` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_PROGRESS_IMAGE_BYTES` | `14` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_KITTY_IMAGES_PRIMARY` | `15` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_KITTY_IMAGES_ALTERNATE` | `16` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_KITTY_PENDING_BYTES_PRIMARY` | `17` | `Output type: uint64_t *` | Not referenced |
| `GHOSTTY_SNAPSHOT_DECODER_DATA_KITTY_PENDING_BYTES_ALTERNATE` | `18` | `Output type: uint64_t *` | Not referenced |

### GhosttySysOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_SYS_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_SYS_OPT_USERDATA` | `1` | `Input type: void* (or NULL)` | Not referenced |
| `GHOSTTY_SYS_OPT_DECODE_PNG` | `2` | `Input type: GhosttySysDecodePngFn (function pointer, or NULL)` | Referenced (`TerminalRuntimeLoader.cpp`) |
| `GHOSTTY_SYS_OPT_LOG` | `3` | `Input type: GhosttySysLogFn (function pointer, or NULL)` | Not referenced |
| `GHOSTTY_SYS_OPT_RANDOM_SECURE` | `4` | `Input type: GhosttySysRandomSecureFn (function pointer, or NULL)` | Not referenced |

### GhosttyTerminalOption

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_TERMINAL_OPT_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_USERDATA` | `1` | `Input type: void*` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_WRITE_PTY` | `2` | `Input type: GhosttyTerminalWritePtyFn` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_BELL` | `3` | `Input type: GhosttyTerminalBellFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_ENQUIRY` | `4` | `Input type: GhosttyTerminalEnquiryFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_XTVERSION` | `5` | `Input type: GhosttyTerminalXtversionFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_TITLE_CHANGED` | `6` | `Input type: GhosttyTerminalTitleChangedFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_SIZE` | `7` | `Input type: GhosttyTerminalSizeFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_COLOR_SCHEME` | `8` | `Input type: GhosttyTerminalColorSchemeFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_DEVICE_ATTRIBUTES` | `9` | `Input type: GhosttyTerminalDeviceAttributesFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_TITLE` | `10` | `Input type: GhosttyString*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_PWD` | `11` | `Input type: GhosttyString*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_COLOR_FOREGROUND` | `12` | `Input type: GhosttyColorRgb*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_COLOR_BACKGROUND` | `13` | `Input type: GhosttyColorRgb*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_COLOR_CURSOR` | `14` | `Input type: GhosttyColorRgb*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_COLOR_PALETTE` | `15` | `Input type: GhosttyColorRgb[256]*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_KITTY_IMAGE_STORAGE_LIMIT` | `16` | `Input type: uint64_t*` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_KITTY_IMAGE_MEDIUM_FILE` | `17` | `Input type: bool*` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_KITTY_IMAGE_MEDIUM_TEMP_FILE` | `18` | `Input type: GhosttyString*` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_KITTY_IMAGE_MEDIUM_SHARED_MEM` | `19` | `Input type: bool*` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_APC_MAX_BYTES` | `20` | `Input type: size_t*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_APC_MAX_BYTES_KITTY` | `21` | `Input type: size_t*` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_SELECTION` | `22` | `Input type: GhosttySelection*` | Referenced (`Terminal.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_TERMINAL_OPT_DEFAULT_CURSOR_STYLE` | `23` | `Input type: GhosttyCursorStyle*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_DEFAULT_CURSOR_BLINK` | `24` | `Input type: bool*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_GLYPH_PROTOCOL` | `25` | `Input type: bool*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_PWD_CHANGED` | `26` | `Input type: GhosttyTerminalPwdChangedFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_CLIPBOARD_WRITE` | `27` | `Input type: GhosttyTerminalClipboardWriteFn` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_SCROLLBACK_MAX_BYTES` | `28` | `Input type: size_t*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_SCROLLBACK_MAX_LINES` | `29` | `Input type: size_t*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_DESKTOP_NOTIFICATION` | `30` | `Input type: GhosttyTerminalDesktopNotificationFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_PROGRESS_REPORT` | `31` | `Input type: GhosttyTerminalProgressReportFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_CONTINUATION_MAX_BYTES` | `32` | `Input type: size_t*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_TITLE_REPORT` | `33` | `Input type: bool*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_MODE_DEFAULT` | `34` | `Input type: GhosttyTerminalModeConfig*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_MODE` | `35` | `Input type: GhosttyTerminalModeConfig*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_UNKNOWN_SEQUENCE` | `36` | `Input type: GhosttyTerminalUnknownSequenceFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_UNKNOWN_MAX_BYTES` | `37` | `Input type: size_t*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_TERMINFO_NAME` | `38` | `Input type: GhosttyString*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_CLIPBOARD_READ` | `39` | `Input type: GhosttyTerminalClipboardReadFn` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_CLIPBOARD_WRITE_MAX_BYTES` | `40` | `Input type: size_t*` | Referenced (`Terminal.cpp`) |
| `GHOSTTY_TERMINAL_OPT_RESIZE_PULL_SCROLLBACK` | `41` | `Input type: bool*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_RENDER_HOLD` | `42` | `Input type: GhosttyTerminalRenderHoldFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_SEMANTIC_PROMPT` | `43` | `Input type: GhosttyTerminalSemanticPromptFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_RESET` | `44` | `Input type: GhosttyTerminalResetFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_XT_CHECKSUM_REPORT` | `45` | `Input type: bool*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_XT_CHECKSUM_EXTENSION` | `46` | `Input type: uint8_t*` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_PROGRAM_STATUS` | `47` | `Input type: GhosttyTerminalProgramStatusFn` | Not referenced |
| `GHOSTTY_TERMINAL_OPT_RESIZE_WINDOW` | `48` | `Input type: GhosttyTerminalResizeWindowFn` | Not referenced |

### GhosttyTerminalData

| Selector | 1.0 value | Candidate documented storage type | Current Terminal source mention |
|---|---:|---|---|
| `GHOSTTY_TERMINAL_DATA_INVALID` | `0` | `Invalid sentinel; no value storage` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLS` | `1` | `Output type: uint16_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_ROWS` | `2` | `Output type: uint16_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_CURSOR_X` | `3` | `Output type: uint16_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_CURSOR_Y` | `4` | `Output type: uint16_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_CURSOR_PENDING_WRAP` | `5` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_ACTIVE_SCREEN` | `6` | `Output type: GhosttyTerminalScreen *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_CURSOR_VISIBLE` | `7` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_KITTY_KEYBOARD_FLAGS` | `8` | `Output type: GhosttyKittyKeyFlags * (uint8_t *)` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_SCROLLBAR` | `9` | `Output type: GhosttyTerminalScrollbar *` | Referenced (`Terminal.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_TERMINAL_DATA_CURSOR_SGR_STYLE` | `10` | `Output type: GhosttyStyle *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_MOUSE_TRACKING` | `11` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_TITLE` | `12` | `Output type: GhosttyString *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_PWD` | `13` | `Output type: GhosttyString *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_TOTAL_ROWS` | `14` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_SCROLLBACK_ROWS` | `15` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_WIDTH_PX` | `16` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_HEIGHT_PX` | `17` | `Output type: uint32_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLOR_FOREGROUND` | `18` | `Output type: GhosttyColorRgb *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLOR_BACKGROUND` | `19` | `Output type: GhosttyColorRgb *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLOR_CURSOR` | `20` | `Output type: GhosttyColorRgb *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLOR_PALETTE` | `21` | `Output type: GhosttyColorRgb[256] *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLOR_FOREGROUND_DEFAULT` | `22` | `Output type: GhosttyColorRgb *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLOR_BACKGROUND_DEFAULT` | `23` | `Output type: GhosttyColorRgb *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLOR_CURSOR_DEFAULT` | `24` | `Output type: GhosttyColorRgb *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_COLOR_PALETTE_DEFAULT` | `25` | `Output type: GhosttyColorRgb[256] *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_KITTY_IMAGE_STORAGE_LIMIT` | `26` | `Output type: uint64_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_KITTY_IMAGE_MEDIUM_FILE` | `27` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_KITTY_IMAGE_MEDIUM_TEMP_FILE` | `28` | `Output type: GhosttyString *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_KITTY_IMAGE_MEDIUM_SHARED_MEM` | `29` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_KITTY_GRAPHICS` | `30` | `Output type: GhosttyKittyGraphics *` | Referenced (`Terminal.cpp`, `Terminal.Tests.VtUpgrade.cpp`, `TerminalVt.cpp`) |
| `GHOSTTY_TERMINAL_DATA_SELECTION` | `31` | `Output type: GhosttySelection *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_VIEWPORT_ACTIVE` | `32` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_VT_PROCESSING_ERROR` | `33` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_SCROLLBACK_MAX_BYTES` | `34` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_SCROLLBACK_MAX_LINES` | `35` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_CONTINUATION_MAX_BYTES` | `36` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_MODE` | `37` | `Input/output type: GhosttyTerminalModeConfig *` | Referenced (`TerminalRuntimeLoader.cpp`) |
| `GHOSTTY_TERMINAL_DATA_VT_GROUND` | `38` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_CURSOR_AT_PROMPT` | `39` | `Output type: bool *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_CLIPBOARD_WRITE_MAX_BYTES` | `40` | `Output type: size_t *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_MOUSE_SHAPE` | `41` | `Output type: GhosttyMouseShape *` | Not referenced |
| `GHOSTTY_TERMINAL_DATA_MEMORY_USAGE` | `42` | `Output type: GhosttyTerminalMemoryUsage *` | Not referenced |

Private placement selectors and the clipboard gate do not occur in these unmodified upstream headers. Their independent current/new allocations and host uses are reviewed in section 5; never interpret their absence here as permission to remove their controls.

## Retargeting review — 2026-12-05

The static review checked remote stable tags, annotated tag and commit
identity, the release source hash and embedded version, upstream 1.0.1 and
1.0.2 changes, current loader uses, and the 1.x ABI and private overlay
boundaries. The follow-up review verified the current archive, dependency
staging, shortcut routing and theme constraints. It records separate
runtime and questions checkpoints and an original-baseline speed gate
applied to each. Provenance authentication, builds, native ABI and product
verification, and paired speed results remain pending in P1–P8.

## Original 1.0.0 authoring checks — 2026-11-07

- `Tools/Get-SpecInventory.ps1 -FailOnFindings`: completed successfully during authoring with **0 blocking findings**. It validates local links, heading anchors, WIP ownership, and current specification inventory; it does not validate native ABI behavior.
- `Tools/Test-Changelog.ps1`: passed; nine valid pending fragments at this checkpoint. No generated changelog edit.
- `git diff --check`: passed for the tracked index change. The new document was separately checked for final newline/trailing whitespace; no violations.
- Inventory completeness checks: 209 unique native function rows, all 71 incumbent loader requirements, 216 target typedef rows plus eight removed typedefs, 314 option/data selectors with documented storage annotations, all 36 target headers, and no omitted changed enum member. The 27 pre-existing named callback declarations and four added allocator callbacks are accounted for. This is source/metadata checking, not native layout or call validation.
- Version-matched API/stability/immutable packaging links returned HTTP 200. Source archive checksum matches the published checksum; local signature verification remains pending.
- `Test-Changes.ps1 -Explain`: emitted a planning-only decision for exactly the three documentation/index/fragment paths. The command returned exit **1**, selected an advisory full build with `SOURCE_INPUT_CHANGED` entries, and listed four interactive groups as pending. No native build or test was executed and no passing test verdict is inferred. The decision was written to the already marked sandbox, `Z:\RedSalamander.Perf\evidence\explain-plan.json`; it is an authoring checkpoint, not qualification of future implementation bytes.

Runtime, dependency, overlay, build scripts, workflows, settings and package outputs are unchanged by this proposal. No implementation acceptance checkbox is complete.
