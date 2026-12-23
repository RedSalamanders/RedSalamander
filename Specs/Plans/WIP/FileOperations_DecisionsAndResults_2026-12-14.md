# I69 File Operations that just work

**ACTIVE · P0 · 21 December 2026** · [Work index](README.md) · [Current behavior](../../FileSystem/FileSystem_FileOperations.md) · [Current popup](../../UI/UI_FileOperationsPopup.md)

**Start ordinary work immediately. Finish what you can safely. Ask once for matching problems and leave the user ready for the next command.**

## What the user should see

A return code alone cannot distinguish a deliberate Skip from a failure. Count what happened and keep the reason in Details.

| What happened | Example result |
|---|---|
| All files copied | **10 copied** · quiet completion |
| The user skipped one name collision | **9 moved · 1 skipped** · quiet |
| The user chose Skip after a lock or access denial left the file untouched | **9 copied · 1 skipped** · quiet |
| The same refusal occurred and the task continued automatically | **9 copied · 1 failed** · name the file and failed action |
| The user skipped everything | **10 skipped** · quiet |
| One file arrived and the user chose Keep original | **Copied; source kept** |
| The user canceled | **Stopped · 3 copied · 7 remaining** or **Stopped · 3 copied** if the remaining count is unknown |
| Source removal is still uncertain | **Couldn’t confirm whether the original was removed** · show the file and both locations |

### Check the result on disk

Move a folder with nine new files and one name conflict into an existing folder. Choose **Skip** for the conflict. Reset between runs and verify the actual contents.

- **A. Skip only.** Expect **9 moved · 1 skipped**. Both conflicting files survive. The source folder stays for that file.
- **B. A different file fails before any change.** Set `FILESYSTEM_FLAG_CONTINUE_ON_ERROR` in the test harness. Assert a separate Skip decision for the conflict. The failed original stays. Expect **8 moved · 1 skipped · 1 failed**.
- **C. The ninth copy arrived but the removal reply was lost.** Keep all nine copies. Test with the last original present, missing and replaced. If removal remains uncertain, show the message above and keep the skip in Details.

Test A and B on one volume and across volumes. In B, block the rename or the cross-volume source read. Use a controlled provider for C. Inject faults first and last, serially and in parallel. Count only observed effects. Skip or Cancel cannot hide an unresolved failure.

<details>
<summary>What went wrong at the start</summary>

Planned at `35486dbac`. Review drift with `git diff --stat 35486dbac -- Common Plugins RedSalamander Tests Tools Specs/FileSystem Specs/UI docs` and `git status --short`. These observations describe that baseline.

| Where | Baseline behavior | First edit to test |
|---|---|---|
| [Move and merge](../../../RedSalamander/FolderWindow.FileOperations.State.cpp) · `RelocateChild` | `SUCCEEDED(hr)` includes `S_FALSE`. Another branch calls `ERROR_PARTIAL_COPY` a skipped collision. Neither status tells us which file moved. | Match the current attempt to the reported change before counting a child or starting another walk. |
| [Diagnostics](../../../RedSalamander/FolderWindow.FileOperations.State.Diagnostics.cpp) → [Queue](../../../RedSalamander/FolderWindow.FileOperations.State.Queue.cpp) → [Popup](../../../RedSalamander/FolderWindow.FileOperations.Popup.cpp) | Diagnostics recognizes some deliberate skips. The queue marks any skipped count as partial. The popup infers skips from an error code. | Derive the result once in the existing [item reducer](../../../RedSalamander/FileOperationItemResultReducer.h) and completion summary. Remove the competing guesses. |
| [Dismissal](../../../RedSalamander/FolderWindow.FileOperations.State.Runtime.cpp) and [Notes test](../../../RedSalamander/SelfTest/FileOperations/FolderWindow.FileOperations.Tests.Notes.cpp) | A partial flag blocks dismissal. The test explicitly expects a chosen Skip to keep the card. | Change the popup contract and test together. Check the actual card, counters and dismissal with notes on and off. Keep the real-failure assertion. |
| [Move cleanup](../../../RedSalamander/FolderWindow.FileOperations.State.cpp) → [Local binding](../../../Plugins/FileSystem/FileSystem.cpp) | The host passes `FILESYSTEM_FLAG_NONE` to `DeleteIfUnchanged`. A read-only original can be refused after the copy succeeded. | Test an explicit cross-volume Move of a read-only regular file separately from Delete and Replace. Never recopy just to retry removal. |

</details>

## Everyday behavior

Refresh affected folders in both panes, keep surviving selections and preserve keyboard focus. On failure, name the file, the failed action and a safe next step.

These are the target behaviors. The domain specifications describe the routes currently covered.

| Decision | Expected behavior |
|---|---|
| OD-1 · Finish quietly | Skip, Keep both, Keep original, agreed Copy-only and policy exclusions belong in Completed. Respect `autoDismissSuccess`. No warning, sound, focus change or accessibility alert. |
| OD-2 · Use only the access needed | Release disposable app locks. Moving a read-only regular file across volumes needs no extra question. Match File Explorer for read-only Recycle. Keep read-only overwrite and permanent deletion protections. |
| OD-3 · Explain permission failures | Suggest opening RedSalamander as administrator only for confirmed protected local work. No automatic elevation, embedded helper or Shell retry. |
| OD-4 · Keep normal work simple | Routine Copy, Move, Paste, Drop and Recycle start without confirmation by default. Keep optional confirmations and required data-loss decisions separate. |
| OD-5 · Ship in two tiers | First Local, SMB and archives, including collected questions in Local and Bridge walks. Qualify remote and device providers separately. Keep one [ABI](../../../Common/PlugInterfaces/FileSystem.h) for host, plugins, Dummy and tests. |

### When to ask

- **F5 Copy / F6 Move.** Show the destination in the existing dialog when Preview covers that pane. Keep Preview open. Let the user cancel large selections during Preparing. Browsing elsewhere must not redirect the task. Merge ordinary folders. On conflict, show both paths, sizes and dates. Offer **Replace / Keep both / Skip / Cancel** where supported. Default to Cancel. Combine read-only replacement into that question. Preview the new name and reveal the actual name.
- **Apply to all** starts off and covers matching items in this task only. On eligible Moves, label the separate action **Delete this source file**. It keeps the destination and never repeats, even with the box checked.
- **Collision rules → Delete source files with matching names…** is a separate choice for this Move. Explain before acceptance that size, date and contents may differ. Default to Cancel. Match two regular files by full name, including extension, at the intended destination using its naming rules. Folder pairs merge normally. Never apply the rule to a folder, a link or a file/folder mismatch.
- **Shift+F5 / Shift+F6.** Offer task presets **Ask** (default), **Skip**, **Replace older** and **Keep both** through `SeedPresetCollisionPolicy`. No saved unconditional Replace.
- **F8 Delete.** Recycle where supported. Ask before permanent removal, including Shift+F8, Shift+Del and Ctrl+Shift+Del. Cancel is the default. A failed Recycle grants no permission to delete. Preserve the separate scopes of **Delete all remaining permanently** and `RecycleUnavailable`. Show the blocking child and how much is already gone.
- **Copy-only Move.** Offer **Copy and keep originals / Cancel** before starting. Default to Cancel. Show affected counts and locations once. A failed write cannot silently change the route.
- **Cancel.** Stop new work and settle in-flight writes. Keep finished files. Discard only proven incomplete files owned by this attempt. Report anything left behind. Late cancellation cannot undo success. Closing the popup hides it. Confirm Cancel all or exit with active work once.

### When work gets stuck

| Situation | What to do |
|---|---|
| A name conflict or lock left the file untouched | Continue independent work. For a lock offer **Retry / Skip / Cancel**. Retry touches one file. **Retry all locked** makes one pass over outstanding locks. |
| The copy succeeded and removal definitely failed | Keep the copy. Offer **Retry removal / Keep original** only for the same unchanged original. Unplanned retention remains visible. |
| Disk full | Pause writes to that destination. Name it and ask the user to free space. Offer **Retry / Skip when full / Cancel**. Omit Skip if the affected storage is unclear. Never repeat completed work. |
| Destination disconnected or write-protected | Pause affected work. Suggest reconnecting or restoring write access. Recheck the destination before **Retry remaining**. Offer **Cancel remaining**. |
| Access denied | Name the blocked step and suggest checking permissions. For an untouched item offer **Retry / Skip / Cancel**. Show the remaining count when known. Reopening as administrator requires a new task for those items. |
| A change may have happened | Preserve copies and recovery files. Make one read-only identity check where supported. A missing path or new occupant cannot prove removal. If still uncertain, block retries and dependent cleanup. Offer **Check original location / Details / Mark checked and dismiss**. Dismissal only acknowledges the issue. |

Use the current localized action labels. Keep the card plain. Put the copyable path, failing call, side, phase, access and share flags, provider status and original OS error in redacted Details. Name a locking application only with evidence.

### Four batch checks

| Case | What must be on disk | What the user sees |
|---|---|---|
| D. Move `A\report.pdf` and `B\report.pdf` onto an existing `report.pdf`. All three differ. Choose **Replace** and **Apply to all**. | The first output survives. The second original stays until it has a distinct destination. Repeat in parallel. | Explain that this task already saved that name. **Keep both** gives **2 moved**. **Skip** gives **1 moved · 1 skipped**. Allow Cancel. |
| E. Copy 2,000 files onto matching names. Choose **Skip** and **Apply to all**. | All files stay unchanged. Trigger the 512-record limit, then the 4 MiB limit with long paths. Never exceed either. | One question, **2,000 skipped**, no warning. A Skip preset needs no question. |
| F. Copy 100 files with ten locked. Unlock them and choose **Retry all locked**. | The other 90 arrive first. Retry only the ten, once each. Repeat with one still locked. | **100 copied** or **99 copied** and the one remaining lock. |
| G. Copy 10,000 files with ten collisions as a folder merge, then as individual files. | On fresh fixtures, 9,990 arrive before any answer. Compare names and contents with Verify off and on. | Same questions, counts, cancellation and results. Repeat with a lock and a managed Move. |

## How to implement it once

1. **Capture the request.** Resolve endpoints, origin, options, permissions and executor once. Give same-folder pasted copies fresh names. Reject self-copy, unsafe aliases, nested destinations, unsafe links and unsupported routes before writing. A merge never overwrites a directory. Revalidate changed facts.
2. **Record each decision.** Use the existing arbiter. The popup and pane mirror one question. Match the answer to task, generation, item, action and observed destination. Ignore stale replies and repeated input. A status code cannot establish consent.
3. **Record what changed.** Keep actual names, identity, publication, verification, source removal, metadata and leftovers per attempt. Count a Move only with confirmed delivery and removal. Restart only a proven untouched attempt with no cleanup pending. Reuse [`ClassifyFailedMutation`](../../../Common/FileSystemRouteContract.h).
4. **Count once.** Roots track dispatch. Count each enumerated file or link once. An atomic folder rename counts as one folder without scanning. Keeping a parent for a skipped child adds no skip. Missing or contradictory evidence after a possible change stays unknown.
5. **Show one result.** Prioritize uncertainty, failure, unexpected loss or leftovers, intentional stop, then fulfilled choices. Feed the same result to the card, queue, badges, taskbar, Issues, accessibility, logs, clipboard recovery, Compare and pane refresh. Retain details on quiet completion.

Reuse the plan, arbiter, reducer and queue. Remove duplicate status checks and unused callbacks as consumers switch. No second engine, compatibility layer or new history system.

## Work left

Finish the outstanding Tier 1 checks before signing off remote providers. Keep independent provider regressions running.

### I68 handoff for another computer

Start with the [I68 delivery record](../Done/FileOperations_CollisionPoliciesAndPracticalDelete_2026-12-02.md#8-delivery-and-validation).
PRs #492, #494, #496, #497, #498 and #499 delivered D-6, D-4, D-1, D-2, D-5 and D-3, respectively.
They paired terminal Recycle HRESULTs with their receipts, scoped SMB Recycle escalation, qualified
file distinctness, resolved overlapping collision rules, retained selected membership for corroborated
Delete, and carried source-removal authority through Native Move. I68 closed R-D1, RB5 and RB6 for the
qualified routes. Its native-profile archive covers focused x64 Debug, Release and ASan Debug and an ARM64
Release cross-build. Use I69 for active File Operations follow-up.

Use the current source-removal contract when replaying D-3. **Delete this source file** authorizes one removal.
An ordinary **Apply to all** answer cannot extend that authority to another file. The explicit
**Delete source files with matching names…** rule has its own confirmation because the two files may contain
different data. It requires the full name and each pair must still prove distinctness and the current revisions
before removal. **Delete all sources with this size and date comparison** repeats only while both relative
comparisons match the confirmed pair. A change to either relation opens a new question. Follow the [current
product invariants](../../FileSystem/FileSystem_FileOperations.md#product-invariants).

Refresh a clean checkout before starting and record the selected commit. Use the other computer's own
authorized, marked test sandbox and disposable files. Check each declared volume or share for the capabilities
the case needs. Acquire the interactive desktop lease with the operator's agreement before exercising Explorer,
foreground input or clipboard. Use the [test sandbox and lease contract](../../Testing/Testing_SelfTests.md) and
the [build and run evidence contract](../../Testing/Testing_RunEvidence.md).

```powershell
git fetch origin main
git switch main
git merge --ff-only origin/main
git rev-parse HEAD
.\test.ps1 -Explain
.\test.ps1 -Suite FileOps -CaseFilter FileOps_RepeatDecisionContracts -Platform x64 -Configuration Release
.\test.ps1 -Suite FileOps -CaseFilter FileOps_ReviewRemediationContracts -Platform x64 -Configuration Release
```

Run those focused cases for a Windows x64 baseline. On a native ARM64 machine, select `-Platform ARM64` and
retain the native receipts. Use `.\test.ps1 -Mode PrePush -Explain` and `.\test.ps1 -Full -Explain` to
inspect the required coverage. Record each executed case, source and build receipt, fixture capability,
prompts and terminal disk/card outcome. Carry skipped cases as open. For hosted coverage, inspect the
[native Release qualification run for the desktop baseline](https://github.com/RedSalamanders/RedSalamander/actions/runs/50744423811)
for actual jobs and results on that revision.

**Resume with the best available fixture.**

| Fixture | Next work and acceptance |
| --- | --- |
| Owned weak-identity SMB share | Run the separate folder-date replay. Check Native and Bridge Copy and managed Move on equivalent nested trees. Record source and target directory times, leaf bytes, retained originals, displayed metadata losses and an inventory of remaining stages. Record identity capabilities. For corroborated Delete or Recycle regressions, use `Delete_NasFileIdInfoUnsupportedByName` and `FileOps_SmbRecycleRefusal` on the applicable registered share. |
| Owned redirected Recycle, oversized Shell item, or independent SMB exports | Close the applicable I68 environment residual. Check the actual Shell status and Recycle contents before attributing the result to endpoint availability. Check source-scoped versus per-item consent and preservation on refusal. On cross-export Move, prove distinctness even when paths differ, with a same-object alias control. Keep the four satellite-language reviews open until a reader checks the prompts. |
| Disposable Local and registered SMB roots | Finish strict metadata preservation and consent for known stream, Mark of the Web and extended-attribute loss. Match source and selection shape across Native inline, Native collected and Bridge SMB timing. Record open counts and throughput with reversed order. Follow the [performance procedure](../../Testing/Testing_PerformanceValidation.md). |
| Native ARM64 | Verify native execution on the recorded source and finish the required PrePush and Full coverage. |
| FAT32, exFAT or live provider fixtures | Check FAT32's per-file limit and exFAT separately. Use a physical MTP device and disposable accounts for live SFTP and OneDrive Personal. Report each unavailable fixture explicitly. |

Keep the real disk-full Copy paused. Skip Google Drive and SharePoint in the follow-up. The
[desktop evidence](#desktop-evidence) records the completed SMB, Local and Curl replays. Use
[PR #554](https://github.com/RedSalamanders/RedSalamander/pull/554) for the merged Curl Rename fix and its
focused x64 evidence.

**16 December checkpoint** · A–C matched disk and card results. Deliberate Skips dismissed when enabled. Failures and uncertain removals stayed visible. All 67 command checks and the 10,000-file Copy and Move cases passed on x64. Both physical drives completed the admission replay. SMB preserved contents and reported lost folder dates. Native ARM64 remains pending.

**19 December interrupted SMB Move** · Test-enabled x64 Debug at `77716d073` twice reproduced a
false partial-copy result at the second Finalizing checkpoint from NTFS to the separate ReFS
volume over Windows loopback SMB. The source reader returned cancellation, which the bridge
reported as unavailable source size. Baseline run
`20261219T102017Z-36572-7c070d1c65324c2a966ba2afbc924be4` recorded the failure with a clean disk
audit. A subsequent run found that cancellation during the stage writer's Commit added a
transfer error even though the task's HRESULT was `ERROR_CANCELLED`.

At `c185e23e8`, the harness lost the reply after a real SMB rename of the destination stage.
Both locations held the exact 65,537 fixture bytes. The card correctly reported uncertain
delivery but also marked the original unknown, even though no source removal started. The
cross-volume and overwrite runs recorded the same mismatch in
`20261219T104832Z-38684-205aa66624214da28f6d7797b8b8b3fd` and
`20261219T104919Z-39324-4ede90aea3e44aee8c114efcec239724`. The 20–21 December checkpoint records the
subsequent live UNC and mapped-drive replays.

The loopback overwrite run at `e66e9dc69` confirmed the corrected result for both a lost
publication reply and unavailable verification. The cross-volume run
`20261219T105928Z-40032-0d3cb51ad17f4d07a81000c764c9119b` found misleading metadata-loss warnings when
cancellation stopped metadata transfer on an unpublished stage.

The corrected test-enabled x64 Debug build at `35be2e0b00bb84ea8c64aea64e37e799466e834c` produced receipt
`45282aed3053aae07ac78d694b21d677c952fe969a7e77650d784eefc02d3d9f` with zero warnings and errors. The focused archive has four runs with clean disk audits.

- `FileOps_SmbManagedMoveLeavesNoStage` passed five times from NTFS to the separate ReFS volume over
  loopback SMB in `20261219T111046Z-38560-eb52d7214b184632966126f76e78e8fe` and twice with NTFS loopback overwrite coverage in
  `20261219T111142Z-11516-b4b2cd8c44a941ef905cf98c9f5061e7`. All 45 cancellation checkpoints fired. The card matched the number of files moved, including
  a stop after two of four moved. There were no leftover stages in these cancellation checks. Each lost publication
  reply and unavailable verification retained the exact 65,537 bytes at both locations. The card distinguished
  unconfirmed publication from unavailable verification and reported the original kept in both cases.
- `FileOps_SmbMixedMove` passed in `20261219T111233Z-39372-911389dfe6dc496aa21b1931874d82dc`. The direct rename and each case-only hop retained
  one exact payload with an unknown receipt. Neither retry nor rollback ran.
- `FileOps_RepeatDecisionContracts` passed in `20261219T111316Z-34736-4996193e0cb442e38c7db567034e9257`.

### Desktop evidence

**20–21 December desktop checkpoint** · The live Windows loopback disconnect replays covered UNC and mapped-drive paths. Eight direct, case-only and managed Move runs passed. Each native run kept one exact payload at the observed name. Managed Move reported uncertain delivery while preserving both exact payloads. Four existing-folder Move runs kept the completed first child and the pre-existing destination file. The second child's receipt matched the disk state before or after server commit. Neither retry nor fallback ran. The production corrections merged in [#540](https://github.com/RedSalamanders/RedSalamander/pull/540) and [#542](https://github.com/RedSalamanders/RedSalamander/pull/542).

The live managed cases used `20261219T114501Z-12552-63043dce261145ff89a4538507ef046e` (UNC) and `20261219T114814Z-30460-3e986a60ed2649ce9a1d922ab92de52a` (mapped). Existing-folder replays were `20261219T122921Z-44560-6fd4c017647143c4bacae3d871873611` and `20261219T123000Z-39960-943c11b286f646c99816924bd169b4cf` (UNC), and `20261219T123038Z-36984-d10a90e65da34be293e2596aa806167d` and `20261219T123114Z-7152-c0e93d44425140c383722bb53d91679c` (mapped).

The focused Debug and Release fixtures used `dfa0e3858d5da4555ea39440b0039de80237eaca`, which differs from `09320525a2ce6b8b60c134870eca53785085eb37` in the nested SMB Copy test fixture. The Debug receipt is `31d0af361bc5b7040901471503e96bff0e742cb16a375b34f2627e9fd25df881`. The Release receipt is `652d16868acae10fceceaeb5107c51072f4aa040fa315d3e9a9ad21cf8b2ccfe`. The new FTP and collected-decision witnesses used `4e9ff212550bbbdacc7af5afc7bb4d4f54bf00ca`. The app-only Debug receipt is `5827e28bac8e5f4e819604c98aca24ceaa1bd1edfa3c196ffa4f7298f2c18fb9`. The separate plugin and Curl executables used receipt `2b83ffc9e1ea421f675073db8636b3341b36dcebb955cb5927c7e8f662ef9d05`. The Curl Rename correction used `ea67abe1a6a3c27b8595db02ca805ac6a6d14cbe` and x64 Debug receipt `c4eaee1052a63d5c5e3c24a83dade3a667269e459dfa40cd19fa73dbc1c9ef56`.

| Check | Observed outcome and archived run |
| --- | --- |
| Stable-ID SMB | Native Copy restored 7/7 folder dates. Bridge Copy and managed Move each restored 8/8. Bridge copied 64 independent files before the nested collision. The target-swap and unchanged-parent-ID ancestor-swap checks preserved the correct occupant and left no stage. `20261220T222114Z-48908-e88796bfe50a4748b784626f57fed126` |
| Archive and metadata | Archive Copy reached Local and SMB. The metadata replay retained real NTFS extended attributes on Native and Bridge Copy and preserved `Zone.Identifier` and a user stream over SMB. `20261220T222410Z-47352-156dfeda5c724194855f88c07f7fd601`, `20261220T222527Z-20996-035abcb72b5e4843a9f5eb8f44d78f24` |
| Cross-volume F6 and F24 | NTFS source ACL probes used ReFS as the destination. The read-only original survived denied cleanup and Retry removed it with no recopy. A separate metadata denial kept the second original and its stream, created no second target or stage and reported one moved and one failed. `20261220T223101Z-47548-27ae70134f45494192647e4962abd6ea`, `20261220T223143Z-45412-aed0bcfeffde408bac4a679615e87c02` |
| Local collection and timing | Folder and selected Copy and both Managed Move runs delivered 9,990 before asking, with ten exact Skips. The swapped destination forced a fresh question without a bulk removal choice. Both lock routes copied all 10,000, and all 12 rotating 512-file samples matched disk. In the collision pairs, collected Native and Bridge delivered 502 before asking. Inline Native asked before copying. The case deferred disk-full and retained the write-protection control. `20261220T230205Z-10940-49b1a463df8a40d88fa3a09169c235d3` |
| Cards and stale decisions | The mixed Move, recursive Delete and verification mismatch matched disk in all four Notes and Auto-dismiss combinations. The failure card stayed visible. The waiting Cut preserved the newer clipboard. Keep both raced an occupied `report (2).txt` and Reveal opened `report (3).txt`. See the exact earlier archives listed below. |
| Attributes and placeholders | Cancel changed the first file only. A no-op showed neither a card nor an alert. When stream removal lost the read-only attribute and restoring it failed, the report named the failure. Confirm and Cancel on a real online-only NTFS placeholder performed zero fetches. The positive hydration control fetched content. The placeholder test used the dedicated fixture at `41da55bca`. A replay requires that fixture. `20261220T223225Z-45108-666c4d303bfd40138b3f17393718d62f`, `20261220T190824Z-48428-7eb7b491e18841fcae1d93277aae822a` |
| Explorer | F8 on ordinary and read-only files made two bin entries without an additional confirmation. The refused file retained its identity and bytes, and the fixture purged only its entries. On fresh fixtures, Explorer Copy, Move, Rename, Create folder, merge, Replace Skip and permanent Delete No matched the disk inventory. The Copy crossed NTFS to ReFS. `20261220T140355Z-9612-c9c962880f8f42108d5a3ede79c76990`, `20261220T224434Z-48560-cbfe4ea02cbd44639c2401a4d12a2192` |
| Explorer permanent Delete | On Windows 11 build 26200, all 16 cases passed on fresh disposable NTFS fixtures. Explorer went first, then RedSalamander went first, with Confirm and Cancel on ordinary and read-only files in both orders. Confirm removed exactly the selected file. Cancel kept its ID, bytes, attributes and timestamp. There were no matching Recycle Bin records or payloads. RedSalamander's expanded card reported one removal or no change as appropriate. Explorer asked once. RedSalamander asked for separate read-only consent after the initial approval and provider refusal. An additional command-path replay canceled at that second question and kept the exact file, with one item left in place on the card. Shortcut to first observed prompt was 114.5–219.6 ms for Explorer and 267.8–327.8 ms for the isolated x64 Debug app. This is a desktop timing sample for permanent Delete. |
| Controlled providers | The fake OneDrive Personal matrix and S3 host Copy, Rename and Delete passed. The S3 plugin passed 237 directory-transfer, 9 exact-generation Delete and 72 containment checks, including uncertain DELETE replies and recovery. The standalone Curl tests passed. `20261220T223346Z-44608-904826a7c4154b12ac9fed46bd66cfe7`, `20261220T224202Z-34956-86388e52a3cf4de482d5119820904906`, `20261220T225221Z-36700-db18312a8296446f80b6bd8780224ffd`, `20261220T225343Z-47988-06d88468b93d4ae2bf3314bcc70af9fb` |
| FTP collision | The earlier Release test expected Replace. The corrected test requires Skip to leave the existing FTP payload and changed Local source intact, with one skipped result and no stage. Both directory Move outcomes passed in the same family. Baseline `20261220T224008Z-34316-c5d6a5f3e6eb43288bfdf3feb560c751`, corrected `20261220T230122Z-44852-fe2ef535f328424abadc1f82163749ec`. |
| Curl Rename alias | The broader Curl run found a false refusal for an explicitly approved replacement over a case-insensitive alias. The first listing skipped the other spelling's timestamp, so the exact-spelling recheck saw different facts. After the fix, the approved Rename committed and preserved the displaced bytes in its rollback sibling. The receipt reported the retained sibling. All 24 Rename checks passed. The full Curl receipt family then passed all 14 cases, and the FTP collision and directory Move family passed again. Baseline `20261221T002121Z-47276-f9b7b6ebf1e54b0e8d843f3b49aacfdc`, repaired `20261221T003733Z-11492-d1cbb59f3c1b410580c9d9932d3f420f`, `20261221T003856Z-44980-871ff281e05f4f2fa46bb70ffdeb3930` and `20261221T003815Z-19636-df953511b81d44a88477bf0c32d91db6`. |
| Directory merge | Local Copy, same-volume Move, Rename with Skip, empty-folder Rename and the reparse-point merge passed. `20261221T001957Z-23448-3e0f9347336b43109f994a90230d43a8` |
| Common commands | Localized conflict wording and the accessible decision overlay passed. Provider-path confirmation, Drop integrity and the retained-source and mixed clipboard journeys passed. `20261221T002640Z-47440-028cc7c424c5462f9ccf90b02f98f6a0`, `20261221T002721Z-41100-f52b1d24a97149069f928e572ae6665e`, `20261221T002802Z-39664-c4695769cabf4458b8713b1ed7d4ae4f`, `20261221T002846Z-3092-a4e697e03cdc4fc88fffe6f3253324d1`, `20261221T002926Z-31068-70c651d086354459854ad41cc9ff14b1` |
| SMB throughput | Four Release samples copied the 2 GiB corpus on the same loopback share in Native/Bridge/Bridge/Native order. Native measured 209.5 and 203.9 MiB/s and Bridge 258.7 and 492.3 MiB/s. The Native folder and Bridge selection shapes differ. The measurements give a local comparison and leave the equal-shape open-count and performance gates open. `20261220T223622Z-37768-95095ee8925843279d40d7ee32b55b72` contains all four runs. |
| Admission | Debug executed 378 Local, alternate-volume and UNC admissions, including 126 cache primes. All 252 measured samples kept the closed inventory and exact bytes after canceling before work. The separate mounted VHDX leg was unavailable in the unelevated desktop session. `20261220T232914Z-47512-2bdfa3e8a00d4e4db591e738d6007977` |

The earlier card matrix archives are `20261219T234516Z-31592-61942ce332f849e1a5f512b8c05e4262` (mixed Move), `20261220T000245Z-27844-1115fe242e034123ac2eb640be33d498` (recursive Delete), `20261220T051725Z-43536-5eaf8d620a9a41b3b5f2027f37ce997a` (verification), `20261220T105106Z-45884-fddb51a3392a46949dad42f01e60a1c3` (clipboard) and `20261220T110028Z-47436-9c18c33e862c4e7faae295271ed66a90` (Keep both).

The permanent Delete comparison ran on `6e3102e1418ba442d4d3fda5af6a137302494e57`.
The x64 Debug receipt is `4303bfa11a133d426879bd0135d61ae1ac7e8c639946c00f68a024b484990ec4`
with source snapshot `4d96755359ea0e10115342a4f84aaaf07fdc511e23e6c120afbd39bba10abc69`.
A test-only AppData adapter kept session and crash artifacts in the marked run. It left the file-operation
code and controls as shipped. The original desktop archives are
`20261221T072759Z-40904-fd0f31213d874babba9617a7b0c73bee` for the shortcut matrix and
`20261221T073037Z-33068-c3799bedc2ed4c768110ddeead0539ff` for the second-prompt Cancel.
Their `artifacts/results.json` and `artifacts/desktop.jsonl` contain the per-case observations.
Both runs removed their owned fixtures. Preserve this checkpoint and collect new receipts when replaying
on a different machine.

**21 December Release replay** · The x64 Release collision and Recycle checks passed. Live SFTP Rename, weak-identity NAS, Windows loopback SMB, and the provider contract rerun passed. Native Copy restored seven of seven NAS folder dates. Bridge Copy and Managed Move each reported eight unrestored dates and verified file bytes. Managed Move also verified source removal. [Run evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-21_154600_i69_release_provider_qualification/README.md)

**21 December interactive qualification** · Full passed the Move collision, Recycle, and provider capability cases and ended with a failed overall verdict. The rebuilt x64 Release run used one Skip answer for 425 long-path Copy conflicts. It also passed the alternate-volume case, the typed partial Copy and retry-note cases, and the focused Move collision and provider rechecks. Retrying a failed listing while copying into an existing destination counted 619 files for a 315-file tree. [Run evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-21_154600_i69_release_provider_qualification/README.md#full-qualification)

**Local PrePush** · Compiler-free validation, all 42 unattended x64 scopes, and all three ARM64 cross-builds passed. Desktop entries are tracked in the interactive evidence. [Run evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-21_154600_i69_release_provider_qualification/README.md#local-prepush)

**22 December Copy listing retry** · The failed listing had closed at 304 files before a fresh provider call added all 315 again. Local Copy now resumes the listing in its active walk after checking the previously consumed entries. On x64 Release at `2c6663a807e2209f0684cb94d7080f7f537484da`, the retry counted 315 files and two directories with zero growth after closure and verified every destination payload. An earlier Skip stayed in effect, and a changed prefix stopped the retry with `ERROR_REVISION_MISMATCH`. All 27 discovery case results passed, including the 10,000-file closure test. Run `20261222T070211Z-54916-55c0b694ab0c453d8d9fc97ec5f6ee44` used receipt `0cb5bf438090b273f0f5f608d658efcf8ee37a51359460cd385c8ca22e8a1441`. The same receipt passed both focused Move regression suites with clean audits in `20261222T071202Z-50724-4e4d0a85e7d542558a7edcffba4d268e` and `20261222T071255Z-49268-622c1c5634e745cf8d1cb3753b0b0cfb`.

**22 December Tier 1 and provider replay** · The x64 Release build incorporated I70. All 27 discovery results passed. Bridge Copy and Managed Move restored eight of eight folder dates on the weak-identity SMB share and verified every payload. Pane refresh and Compare share a per-source result index. The collision replay verified a fresh question when a comparison changes, the one-item Skip, and a later Skip with **Apply to all**. Change Attributes, archive, localization, and focused Recycle checks passed. The controlled provider suites and the registered FTP, SFTP, SCP and S3 checks passed. The S3-to-Local folder Move reported Copy-only and verified both payloads. [Run evidence](../../../Measurements/TestRuns/83362b62bc84/FileOps/2026-12-22_123000_i69_tier1_and_provider_checks/README.md)

**23 December x64 Release desktop checks** · On merged main at `46dd84d81e9bd30afda06d074ba4d6d2729c321b`, File Explorer and RedSalamander passed F2 Rename with Escape and Enter. Both preserved the NTFS file ID, bytes and last-write time on commit. RedSalamander's second pane picked up the new name. Canceling an Explorer Cut pasted into RedSalamander kept the Cut usable. The next Paste moved the file once and consumed the Cut. Replacing the clipboard during confirmation prevented the Move and preserved the newer text. A mixed Move kept both versions of the skipped conflict and moved its sibling. Clicking **Cut retained items again** published only the skipped source. [Run evidence](../../../Measurements/TestRuns/46dd84d81e9b/FileOps/2026-12-23_084027_i69_release_desktop_checks/README.md)

**23 December retained Cut through UI Automation** · An out-of-process Invoke selected **Cut retained items again** on x64 Release. The command then crashed during its synchronous address-bar repaint, before the clipboard write. Deferred pane painting fixed the crash. On the fixed production x64 Release build, both UI Automation and a mouse click published a fresh Move drop containing only the skipped source, preserved both conflicting files, and left the sibling moved. Both runs restored the saved clipboard and exited normally. [Run evidence](../../../Measurements/TestRuns/39776167f086/FileOps/2026-12-23_180435_i69_retained_cut_uia/README.md)

**Outstanding qualification** · Desktop Full and native Windows ARM64 execution remain open. Explorer Create Folder was checked on disk. Wider paired Explorer timings, equal-shape SMB timings and open counts, and human translation review remain open. FAT32, exFAT, oversized or redirected Recycle, physical MTP, and live OneDrive Personal still need fixtures. A live weak-identity SMB disconnect replay remains open. Real disk-full Copy stays paused. Live Google Drive and SharePoint are deferred.

<details>
<summary>Focused x64 results and regression checks</summary>

The focused checks used test-enabled x64 Release on local changes to `35486dbac` with DxUi `912cb21f4ba8a0ad9cae3a5cf8f66d3c210ac58e`. Build N used `-ProjectNames RedSalamander` after low disk space interrupted builds. All 166 N outputs matched the receipt. The 21 final focused runs reported 145 passes including setup and cleanup, one unsupported SMB check and no failed cases. The harness leaves overall coverage unevaluated. All 292 source, localization and documentation checks passed. The full qualification matrix remains open.

Run times use UTC on 16 December. Build receipts identify the source snapshot, toolchain and outputs. Retest after a change.

| Build | Build receipt ID |
|---|---|
| A | `58caadce29d99cfe65f5d235351f3b1e2c3cabda29c6c7287b018538a88a7be6` |
| B | `f1274b3d511e617c3fa9805cd22e84654bf8d5dcb858dea43fae416c6077a5c3` |
| C | `d1e3f4064f5c53b7cca24041d6916579059fc665c775783bfeac96e66fb1df3c` |
| D | `632cfb6eda08259b2639b8e0162f4e16b51a8aca1427ab9082411b394e03ccc8` |
| E | `43ab7d3fd43132affbc3c2f7f27ac301adb40b4bebe6a4aeccc593d98db9af2a` |
| F | `d8a951b33eb2224bcadab5b5e9760f525d749e5fb1f9a4d6b36ea474b704f1a7` |
| G | `f7c482a7e231d101e987fa92654f53222987803345aa36873f24e8f06f757472` |
| H | `009f7ae2196d93e59c41c77adb210dbaf9cb720a43445fe6074e00526ead58f8` |
| I | `53b0193c52f736b474899c6e9bc3f19ceebb125daf011f7c172450474590473e` |
| J | `2644097d1024e15400491b4b0a2094fe03145f4c608237bf1b32dd6d5fe7a78b` |
| K | `8aa77e5cbbb563560cb12b2110bc14b3da8662cc81a77e129ec794fe4b46b4c0` |
| L | `7da0044179d8b2b31f7d5408afbe4132faec2b0619bb5df1349b39deb341e909` |
| M | `cd84a281a1223d310ddefcd871713c82a2d77da9b0bf12a08eac23000f025e4a` |
| N | `0e48a5d642f5a9b3d29635b77edb64aabb7c38323fee39e6715b09e025331761` |

| What was exercised | Build and UTC run | Result |
|---|---|---|
| Commands, Preview and bulk removal | B `043507Z`, `043652Z` · H `133146Z` · I `145403Z` | Two languages and all 67 commands passed. Covered Preview, redirecting a folder during F6 preparation and three matching names including a nested file. Separate tests covered one-file removal without a source ID and bulk exclusion of mixed types and links. |
| Queue, archive and clipboard | B `042147Z`, `042909Z` · E `094824Z` · I `145146Z` | Queue count and cancellation, Clipboard Move, confirmation Apply/Cancel, ZIP masks and duplicate output names passed. |
| Results and recovery | I `144605Z`, `144714Z` · J `154921Z` · K `162951Z` | Two drives passed 7/7 including A–C, atomic rename, read-only restoration and warning on restoration failure. Guarded Move, hard links and Replace older counts passed. J fixed a caption expectation and passed ten frames. K passed all four stopped Copy summaries. |
| Folder results | H `134106Z`, `134221Z`, `134345Z`, `134640Z` · K `162650Z` | Identity, restoration and parallel progress passed. With one or four workers, skipping a blocked folder kept its child and blocker, delivered two siblings, and counted the Skip once. |
| Partial operations | E `100914Z`, `101039Z`, `101222Z` · G `125505Z`, `125658Z` · I `145253Z` | Cross-volume partial Move, ancestry, repeated storage operations and Delete passed. Each lost Rename reply left one recoverable file without retry. |
| Recycle | F `115635Z`, `115911Z`, `120059Z` · J `154757Z` | Ordinary and read-only files reached the bin on ReFS and NTFS without a question. The read-only bit survived. Long-path Skip preserved the exact file and recycled its short sibling. All owned entries purged. Explorer comparison still pending. |
| Metadata | C `061000Z` · I `145851Z` | Partial streams, real NTFS extended attributes on native and verified copies, and simulated download consent on files and folders passed. |
| Batches E and F | E `092627Z` · H `132748Z` · I `144332Z` | Both caps, one question for 2,000 conflicts and Cancel retaining 513 Skips passed. All 12 disk-full replacement cases passed. A competing download question saw 512 settled Skips. Unlocking ten delivered 100 files or 99 with one still locked. |
| Folder comparison | H `132748Z` · J `154347Z` · K `162650Z` | All 12 rotating 512-file samples matched on disk. With ten collisions, both collectors delivered 502 before asking. Native inline delivered zero first. Timing remains diagnostic. |
| Controlled providers | I `144051Z`, `150002Z` · K `162350Z` | Settings, plugin contracts and Curl passed. S3 passed 237 directory, 72 replacement and 50 multipart checks. Graph passed 312, Google Drive 61 and Curl 267. Live accounts and MTP remain open. |
| Separate SMB storage | E `093727Z`, `093859Z` · F `120300Z` · I `150119Z`, `150409Z` | Cancellation, name reuse and verified local recycling passed. A Recycle check disagreed with a successful task once. The unchanged replay passed 11 checks, including all five refusals. Exact-ID Rename skipped. Lost UNC replies preserved one copy. Native restored 7/7 folder dates. Bridge Copy and managed Move each delivered 350 files and reported 0/8 restored dates. |
| Admission timing | E `101338Z` | 246/252 samples completed. A 4,096-file Local and loopback SMB Move timed out during preparation. Identity checks used 55.65 of 57.18 s. All originals matched and only the marker remained at the destination. This bypasses pane commands. |
| Case G | D `080842Z` · L `165545Z` · M `174304Z` | Four 10,000-file copies passed with Verify on and off. Both lock cases delivered all 10,000. Managed Move withheld the bulk choice after 9,990 deliveries. M reproduced it after 290. The test canceled without losing originals. Admission holds an object ID. Collection records both revisions. |
| Move after the output index fills | N `193215Z` | All 3 checks passed on the focused build. With Verify off and on, 290/300 files moved before one question and ten Skips. Swapping the next destination for a same-size, same-time file forced a second question without bulk removal. All ten skipped originals remained. The C audit found only the existing note. |
| Case G replay | N `193500Z` | All 3 checks passed. Both lock cases delivered all 10,000 files. Each of five copies and two managed Moves delivered 9,990 before one question and ten Skips. The changed-target control passed. These cases check whether the rule is offered. The three-pair command test exercises removal. The C audit found only the existing note. |
| Two drives, C to D | N `195136Z`, `195232Z` | The 7 directory merge and 10 safety checks passed, including guarded Move, hard links and the full popup review. Both disk audits flagged only the existing C note. |
| Admission replay | N `195629Z` | All 252 measured samples finished with the same timeout, on C with D as the alternate. The six alternating 4,096-file Local and loopback SMB Move samples took 691–812 ms. This measures admission only. The optional mounted-volume case required elevation and did not run. The C audit found only the existing note. Temporary setup removed. |
| Command replay | N `202135Z` | 67/67 passed, including Preview, provider paths and the separate matching-name rule. |
| Repeat decisions and cleanup | N `201137Z`, `201227Z`, `201316Z`, `201616Z`, `201803Z`, `201948Z`, `202042Z` | Curl lost reply, Drop, Unpack, repeat policy, parallel Move Skips, queued admission and permanent deletion passed. Nested Keep both needed one question for 1,000 files. |
| Placeholder and queue order | N `202454Z`, `202546Z` | Both passed after enabling the alternate drive and correcting the queue case name. The earlier attempts skipped the link case (`201714Z`) or selected no test (`201856Z`). Both C audits flagged only the existing note. Temporary setup removed. |
| SMB replay | N `202723Z` | 11 passed including all five Recycle refusals. Exact-ID Rename skipped as unsupported. Native Copy restored 7/7 folder dates. Bridge Copy and managed Move each delivered 350 files and reported 0/8 restored dates. No fixture or temporary configuration remained. |
| NTFS, prompts and settings | N `203356Z`, `203505Z`, `203609Z`, `203743Z`, `203844Z` | Notes, F8, all seven mirror scenarios, Cut/Paste and Confirmation Apply/Cancel passed. F8 kept the read-only bit without another question. Long-path Skip preserved the original. All five owned bin entries were purged. |

Keep the lifetime and single-dispatch regressions from A (`022235Z`, `023102Z`). The S3 timing check missed the target on F (`112651Z`) and passed unchanged on G and H. On C the disk audits flagged the existing cache-retirement note. On D the N runs flagged a separate DxUi SDK folder. Both items were preserved. All temporary configurations were removed after use.

On NTFS, denying attribute writes left all three read-only originals in place with error 5. All three ordinary files remained removable. Delete-only handles worked on read-only files when the caller could write attributes. Both disposable probes cleaned up.

</details>

- **Batch operations** · Deeper native conflicts and folder Moves still ask inline. Check those routes before expanding collection. Repeat the [paired comparison](../../Testing/Testing_PerformanceValidation.md) on SMB. Use `REDSALAMANDER_FILEOPS_COMPARE_LOCAL_FOLDER_ROUTES=1` on disk and `REDSALAMANDER_FILEOPS_COLLECTED_10K=1` for G.
- **Metadata and prompts** · The online-only NTFS Delete, Explorer Recycle and paired permanent Delete comparisons passed. Finish strict preservation, wider paired Explorer timings and the remaining storage comparisons.
- **Provider evidence** · The stable-ID SMB and mapped-drive replays passed. The weak-identity SMB replays verified folder dates and a controlled UNC loss after each rename step. The provider run evidence records each live route and the controlled coverage.

**Finding IDs** · The [earlier reviews](#earlier-reviews) define F01–F27 (I69 findings), A1–A10 (access audit) and R IDs (I63 checks carried by I64).

<details>
<summary><strong>Tier 1 — Local, SMB, archives and the common UI</strong></summary>

### 1.0 Reproduce before changing the warning

- [ ] Record A–C and one real Explorer discrepancy. Log the first failing call and requested rights. Compare files, prompts and timing on equivalent disposable trees with the same unelevated account, ACLs, filesystem, open handles and network conditions. Reset and reverse the order. Document OD-3 as an intentional difference. RedSalamander never elevates automatically.

### 1.1 Protect the originals

- [x] **Case D** · Check the [destination mapping](../../../RedSalamander/FolderWindow.FileOperations.cpp) across the selection. Serialize writes to the same name under destination naming rules. A repeat rule cannot overwrite an earlier output or use it to discard another source.
- [x] **Delete source** · Update [invariants 13a–13c](../../FileSystem/FileSystem_FileOperations.md#product-invariants), [popup and mirror](../../UI/UI_FileOperationsPopup.md#delete-source-i68-d-3), help and tests together. Remove same-size repetition from the checkbox. Keep explicit bulk rules task-local. Recheck both files, distinctness and eligibility before removal. Verify the identity on the destination handle held during removal. Changed or conflicting facts require a fresh decision. Recycle first. Permanent deletion still requires separate consent.
- [x] Test three regular file pairs with matching names but different contents. Two pairs match in size with different dates. The third differs in size inside a merged folder. With **Apply to all** checked, deleting the first source must still ask about the second. On a fresh run the explicit name rule gives **3 sources removed · destinations kept**. Verify destination bytes. Separately test both file/folder directions, links, case-sensitive names and a swapped destination.
- [x] Reproduced a Native Move merge stopping on a Recycle access denial. The repaired Native and Managed cases preserved the refused originals and their destinations, reported the item failure, and moved unrelated files. Both unavailable-Recycle cases accepted one-item **Keep source** and continued without granting permanent deletion. [Run evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-21_132223_i69_move_source_removal/README.md)
- [x] Verified matching-name and relative-size/date choices for eligible pairs. **Delete all sources with this size and date comparison** removed three matching originals and asked on three different pairs. The checks included a date-only change, a size-only change after an ordinary checkbox grant, and a return to the original comparison. The x64 Debug cases passed and the ARM64 Release application cross-built. [Run evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-21_132223_i69_move_source_removal/README.md)
- [x] Verified the one-attempt Recycle retry in x64 Release. A one-time access denial and a one-time missing-bin report both recovered on the second attempt after rechecking the files. A repeated refusal offered a separate one-file decision. **Keep source** and **Permanently delete** each preserved the destination and let the next file move. [Run evidence](../../../Measurements/TestRuns/4cb089111a23/FileOps/2026-12-21_154600_i69_release_provider_qualification/README.md)
- [ ] **F05, F06, F07** · Check the [Local Copy loops](../../../Plugins/FileSystem/FileSystem.FileOps.cpp) before each retry. Switch from native Move to a merge walk only after proving the first attempt changed nothing. Preserve every child's result. Inject a disconnect after an SMB rename on UNC and mapped paths, including both case-only hops. A lost rename reply is a hypothesis to test.
- [ ] **A2, A3, A5, A6, A7, F25** · Request minimum rights per step. Test ordinary and read-only files with Delete allowed and attribute writes denied. Keep both needs no destructive access to the occupant. Release only disposable app-owned watches, previews and thumbnails, then restore watches. Never close another program's handles or discard unsaved edits.
- [x] **A1, A4** · Before removing a read-only regular original on an explicit cross-volume Move, confirm delivery, required verification and identity. Prefer [extended disposition](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-fsa/4c26c8cb-5a8f-4339-a372-b315c4974131) with `FILE_DISPOSITION_FLAG_IGNORE_READONLY_ATTRIBUTE`, `DELETE` and `FILE_WRITE_ATTRIBUTES`. Clear the attribute only if extended disposition is unsupported. Access denial never triggers fallback. If removal fails, restore it on the same surviving original and report restoration failure. Never transfer permission to another item, Delete or Replace. Keep invariant 15 for sources without stable IDs.
- [x] **Recycle** · Compare ordinary and read-only files with File Explorer under the same [delete confirmation settings](https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-admx-windowsexplorer#confirmfiledelete). Avoid duplicate prompts. Inject `COPYENGINE_E_RECYCLE_PATH_TOO_LONG` for one path over 260 characters with the original intact. Recheck identity before offering per-item permanent deletion, Skip or Cancel (default). Skip preserves that file and a short sibling still recycles. Never infer a missing bin from length or offer deletion after uncertainty.
- [x] **F24** · A failed metadata inspection proves nothing about encryption or streams. Check before reading protected content or allowing cleanup. Deleting a local online-only placeholder must not download it.
- [ ] Reject only the [oversized file](https://learn.microsoft.com/en-us/windows/win32/fileio/filesystem-functionality-comparison) on FAT32 (4 GiB or more). Retain its source, report the failure and continue independent files. Test exFAT separately. Compare known needs including staging with [available space](https://learn.microsoft.com/en-us/windows/win32/api/fileapi/nf-fileapi-getdiskfreespaceexw). Label estimates. Avoid a full scan. Test a disk filling mid-copy.
- [x] **F19, F20, A10** · [Unpack](../../../RedSalamander/FolderWindow.FileSystem.Commands.cpp) must keep affected archives when a mask excludes payloads, nothing matches or a later archive overwrites an earlier output. Test two ZIPs containing different `a.txt` files. Require consent and a surviving output for every payload before cleanup. Preserve backup paths. Check the [dialog tests](../../../RedSalamander/SelfTest/Commands/Commands.Tests.Dialogs.cpp) against the surviving outputs.

### 1.2 Make results dependable

- [x] **Partial Delete** · Show the blocking child and retain the actual removed count on Skip or Cancel.
- [x] **A–C and atomic Move** · On two drives the card matched the files on disk. A renamed folder kept its identity and counted once. Quiet Skips and failures stayed distinct with Notes and automatic dismissal on and off.
- [x] **F09, F10, F11, F12 result matrix** · Delete with a kept child, mixed Copy-only Move and verification mismatch matched disk with Notes and Auto-dismiss set independently. Each Skip had a matching decision. The verification failure stayed visible.
- [ ] **F13, F16, A8** · Recheck Cut just before consuming the clipboard once. Cancel before readiness changes nothing. Never overwrite newer clipboard data. Race Keep both so `report (2).txt` is taken. Reveal and Compare must use `report (3).txt`. Run Change Attributes on a cancellable worker, keep a no-op quiet and report any failed restoration.

### 1.3 Let independent files finish

- [x] **E and F on supported Bridge Copy routes** · In one task, show a single early explanation at the item or memory limit. Retry only the untouched locks. Keep a file that remains locked available for another decision.
- [x] **G · Selected files and folder Copy** · On disk, 9,990 independent files arrived before one question about ten conflicts. All names and bytes matched with Verify on and off. Both lock cases delivered all 10,000 files.
- [x] **G · Managed Move** · On both Verify settings the matching-name rule stayed available after 9,990 deliveries. One Skip preserved ten originals. A different file with the same size and timestamp invalidated the bulk choice on the 300-file control.
- [ ] **Wider collection** · Native Copy and the [bridge](../../Core/Core_FileSystemBridge.md) share the queue for eligible files. Compare native inline, native with collection and host walks on SMB for throughput and open counts. Before extending the routes, check plugin calls, progress, links, metadata, cancellation and cleanup.
- [ ] Defer untouched items without open handles. When independent work finishes, show one question at a time in collection order with the number left. At 512 records or 4 MiB, ask early and explain once. On **Apply to all**, recheck waiting items immediately. Resolve matches and apply rules or presets before deferring later items. Ask again if the risk changes.
- [x] **Queue** · Keep the task's slot in the first version. Show the actual blocked count, for example **2 tasks waiting behind this question**. Verify that answering or canceling unblocks tasks in order.
- [x] **Retry all locked** · Recheck both sides of each outstanding lock once. Retry only unchanged, untouched items with no cleanup pending. Exclude published copies, removal retries and uncertain results. Show any remaining locks.
- [ ] A destination-wide failure interrupts the question. Retire the old question, pause affected work and resume with fresh facts. For a collected replacement, prove that disk-full Retry rechecks both files after removing the partial stage. Test Cancel, a changed occupant and a repeated failure. Defer folder cleanup and timestamp restoration until children settle. On Cancel leave untouched originals in place. A published Move needing removal retains its exact cleanup authority separately.

### 1.4 Keep the defaults useful

- [ ] **Metadata** · Track preserved, absent, inapplicable, changed, omitted, failed and unassessed separately. Preserve merge-folder metadata and report unexpected permission loss.
- [ ] Keep ordinary compatible Copy fast and silent. [Local Copy](../../../Plugins/FileSystem/FileSystem.FileOps.cpp) can expose a new file before metadata transfer. When loss needs consent, decide before creating the final name or use a discardable private copy. If neither works, stop before writing. Report unexpected loss found after publication and keep the copy. Never offer a retroactive Skip.
- [ ] For compatible Copy with known loss of Mark of the Web, named streams or extended attributes, offer **Copy anyway / Skip item / Cancel**. Limit **Apply to all** to the same task, destination, provider profile and proven loss classes. Test 50 files losing only the marker (one question if checked), then one losing another stream (ask again). Count the marker and its stream once. No bypass of strict preservation, EFS, verification or Move protections. Check sparse expansion and hydration first.
- [x] **Preferences → Confirmation** · Five switches after File Operations cover Copy, Move, Paste, Drop and Recycle. Resolve policy once per command origin without provider calls. Count existing dialogs as confirmation. Preserve mandatory protections and the saved `fileOperations.mirrorDecisionsInPane` value. Test missing and invalid settings, reload, Apply and Cancel.

**Settings** · Keep the [schema](../../SettingsStore.schema.json), controls, behavior and tests together.

| Setting | Default and scope |
|---|---|
| `fileOperations.metadataPolicy` (proposed) | Default `compatible` allows ordinary timestamp or attribute differences. `requirePreservation` requires proof before publication. Allow a task override. |
| `confirmations.confirmOn` | Off for `copy`, `move`, `paste`, `dragDrop` and `delete`. Each command uses one switch. Still proposed, off for `nonEmptyDirectoryDelete` and `directoryMerge`. Follow-up `userMenuCommand` defaults on. |
| `confirmations.showMessage` (proposed) | On for `metadataCompatibility` in an existing question. Follow-up defaults on for `stopSearch` and `offerCreateMissingFolder`, off for `closeFindResults` and idle `closeApplication`. |

Leave `hiddenSystemFileDelete`, `hiddenSystemDirectoryDelete`, `hiddenSystemFileOverwrite`, `readOnlyFileDelete` and `readOnlyFileOverwrite` out of `confirmOn` until each has a distinct approved effect and default.

### 1.5 Prove the whole workflow

- [x] **F27** · Index final results once for pane refresh and Compare. Keep the actual published path for a renamed or **Keep both** destination.
- [ ] **A9, F27 checks** · Verify affected-only pane refresh, selection and focus, and distinct `/Docs` and `/docs` where case matters. Measure start and completion at 1,000 and 10,000 items, SMB opens, and 100 collected conflicts. Targets are p95 ≤ 1 ms for policy selection over 1,024 roots and ≤ 50 ms for showing a ready question.
- [ ] **F22, F23** · Correct the plugin, cloud and S3 guides against actual admission. Remove unmeasured SMB offload or block-clone claims. Repeat Explorer comparisons for Copy, Move, Rename, Create folder, Replace, merge, Recycle and permanent Delete.
- [ ] Cover both directions among disk, SMB, local sync folders and mounted archives. Reject unsupported directions before work. Mounted 7-Zip is export-only. Pack and Unpack have separate dialogs. Include aliases, links, hard links, hidden children, long paths, Unicode, sparse files, stale destinations, changed permissions, different volumes, disconnected shares and write-protected media.
- [ ] Exercise pane, Paste, Drop, Find, Compare, Viewer, extensions, F2, batch rename, Change Case, F7 and Ctrl+F8. Same-folder pasted Copy gets a new name. Same-folder Move changes nothing. Preserve mandatory task ordering even in Parallel. Check Verify, link policy, bandwidth, buffers, queue order and diagnostic limits against [settings](../../Core/Core_Settings.md).

</details>

**Other prompts (I69 follow-up)** · User Menu, Find, idle Exit and missing-folder prompts do not block Tier 1. Ask before changing state. Cancel launches nothing. Offer creation only for a missing final component under a writable parent.

<details>
<summary><strong>Tier 2 — check each provider separately</strong></summary>

These are risks found in source review. Reproduce each with controlled failures before claiming provider support. Withhold destructive recovery while the effect of an earlier request is unknown. Local success cannot clear a provider risk.

| Provider | Required evidence |
|---|---|
| [S3](../../FileSystem/FileSystem_S3.md) · F01, F14, F15 | Verify that the [journal](../../../Plugins/FileSystemS3/FileSystemS3.Directory.cpp) records a pending removal before DELETE. Lose the reply after success and preserve the destination. Check versioned, suspended (null version) and unversioned keys, paging, markers, skipped keys, partial deletion and new arrivals. Verify the restored object before releasing its backup. Keep Delete and Move. Recheck each current object immediately before removal, disclose the same-ETag race and preserve recovery records, delivered objects and backups on uncertainty. |
| [Google Drive](../../FileSystem/FileSystem_GoogleDrive.md) · F02, F04, F17, F21 | Add a child after the last listing in a [folder merge](../../../Plugins/FileSystemGoogleDrive/FileSystemGoogleDrive.cpp). Keep the folder unless the service enforces emptiness and identity at removal. Test shared roots, cancellation and routing with Verify on and off. |
| [OneDrive and SharePoint](../../FileSystem/FileSystem_MicrosoftDrive.md) · F03, F04, F15 | Keep the [last upload fragment](../../../Plugins/FileSystemMicrosoftDrive/FileSystemMicrosoftDrive.cpp) private until validation and Commit. Test empty, exact and short final fragments, extra input, cancellation and lost replies. Keep Replace off the bridge upload question until the final write can enforce the approved revision. Check Keep both and Skip against the original bytes. |
| [FTP, SFTP and SCP](../../FileSystem/FileSystem_FtpSftpScp.md) · F04, F17, F18 | Check each protocol. Propagate cancellation through upload and final rename. Recheck the occupant. Disclose approved backups once with their locations. Preserve unexpected backups for recovery. |
| [MTP](../../FileSystem/FileSystem_Mtp.md) · F08, F26 | Disconnect between removal and rename. Preserve the journal, temporary item and any new occupant. Align advertised and actual timeouts. Test reconnect and stale sessions. Keep destructive host commands disabled. |

For every provider, check the actual executor before offering Replace. A same-size, same-time substitute must fail identity and revision checks. Test both directions with Local and SMB, supported archive exports and relevant remote pairs. Keep [IMAP](../../FileSystem/FileSystem_Imap.md) and S3 Table read-only. Exercise missing and contradictory reports with Dummy. Record unsupported and untested routes separately.

</details>

## Earlier reviews

<details>
<summary>Finding definitions, I63 priorities and related plans</summary>

I69 absorbs I18 and I64. Both IDs are retired. Recheck historical source locations against the revision under test.

```powershell
git show 35486dbac:Specs/Plans/WIP/UI_ConfirmationPreferencesAndOperationOutcomes_2026-09-08.md
git show 35486dbac:Specs/Plans/WIP/FileOperations_CollectedCollisionsAndResiduals_2026-11-11.md
git show 35486dbac:Specs/Plans/WIP/FileOperations_DecisionsAndResults_2026-12-14.md
```

| Priority | I63 checks | What to verify |
|---|---|---|
| Tier 1 | RB1–RB4, RB7–RB9, RU7–RU8 | Correct size, dates and bytes in card, tooltip and UIA. Bound skip details, count actual replacements, check bulk eligibility and translations, separate permanent-delete actions and prevent blanket Skip on unavailable Recycle. |
| Tier 1 | RB10–RB14, RP2–RP3, RU2–RU4 | UNC aliases, sharing and open counts, link/type changes, 1,000 atomic replacements under a reader, 500 collisions, 2,000 policy items, guard exits, retained consent, read-only restoration, failed metadata inspection and plugin contract tests. |
| Tier 1 | RE2–RE3, RU5, RF7, RF9 | Concurrent queue admission, queue order in `FileOps_IdentityInterlockWaiting`, pause during preparation, readable wrapped results and no stale progress from a different file. Coordinate queue checks with I60. |
| I69 follow-up | RA1–RA3, RU1, RD1–RD2, RE1, RU6 | Right-click, Quick Search and Terminal focus, inactive selection, focus assertion and gallery. Temporary name recognition and cost, `FileOps.Queue.HeadHoldUs` and allocation costs. |
| I69 follow-up | RF1–RF6, RF8, RF10, RP1 | Layout baseline and shift, numeric widths, reveal and collapse, scroll anchor and gutter, idle cadence, deterministic gallery and layout documentation. Coordinate graph typography with I31. |
| I69 follow-up | RG1–RG3, RX1 | Resolve keep-awake during long preparation, test a real task and record Modern Standby evidence or a skip. Check the original I63 defaults against shipped behavior. |

RB5, RB6, R-D1 and RW1 remain closed. [I60](PreProduction_ReadinessAndSimplification_2026-11-07.md) owns queue fairness and shutdown coordination. [I62](ExplicitStateMachines_2026-11-10.md) owns state transitions. Preserve [I57](DeliveryReview_Remediation_2026-10-31.md) restart notices and the existing [I25](FileOperations_S3PathStyleCopyAndHarnessResiduals_2026-09-15.md), [I3](FileOperations_RemainingStressValidation_2026-08-04.md), [I29](FileOperations_PostMergeQualification_2026-10-05.md), [I34](Repository_QualificationFollowups_2026-10-22.md) and [I0](FileSystem_GoogleDrivePluginPlan_2026-03-08.md) scopes. Keep actual item paths, kind, action and available identity for [H3](Operation_FileOperations_LaterFeatures_2026-09-05.md). Persistent history and Undo remain on hold.

</details>

## STOP conditions

- Stop the affected operation if proceeding could destroy the only copy, reuse stale consent, or retry a change with an unknown outcome. Keep recoverable files and explain the next safe action.
- Withhold the affected route if the host, provider, ABI or owning contract disagree about what changed. Reconcile them and verify the result on disk before enabling it.
- If a fix needs a new DxUi pin, pause that part for the producer change and consumer validation. Continue independent work.

## Tests to start with

Use these focused tests during changes. The two-drive and SMB cases need registered, disposable roots. For A–G, check bytes, visible results and the number of questions and retries. Match each run to its build receipt.

```powershell
.\test.ps1 -Explain
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_ClearflowPhase01_DirectoryMerge -AllowAlternateVolumeTestRoot -Interactive
.\test.ps1 -Suite FileOps -CaseFilter Phase7_RecycleBinTestItemsPurged -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_R0fSmbContainment -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_Notes -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOps_QueuedAdmissionContracts -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOps_IdentityInterlockWaiting -Interactive
.\test.ps1 -Suite FileOps -CaseFilter Beeline_CopySkipLinksKeepsPlaceholders -AllowAlternateVolumeTestRoot -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_DecisionMirror -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOps_CollectedCollisions
.\test.ps1 -Suite FileOps -CaseFilter FileOps_CollectedCollisionDecisions -Interactive
.\test.ps1 -Suite FileOps -CaseFilter R0fGraph_FakeGraphReadWriteCreateRenameRecycle
.\test.ps1 -Platform x64 -Configuration Release -SkipBuild -Suites standalone.plugin-contract,standalone.settings-schema,standalone.filesystem-curl
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_SafetyRemediationContracts -AllowAlternateVolumeTestRoot -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOps_RepeatDecisionContracts -Interactive
.\test.ps1 -Suite FileOps -CaseFilter FileOpsFamily_AdmissionBaseline -AllowAlternateVolumeTestRoot -Interactive
.\test.ps1 -Suite FileOps -CaseFilter Phase10_PermanentDelete -Interactive
.\test.ps1 -Suite Commands -CaseFilter cmd_pane_fileops_confirmation_provider_paths -Interactive
.\test.ps1 -Suite Commands -CaseFilter cmd_pane_fileops_routine_and_with_options_commands -Interactive
.\test.ps1 -Suite Commands -CaseFilter cmd_pane_clipboardPaste_uses_preferred_move_effect -Interactive
.\test.ps1 -Suite Commands -CaseFilter folderView_drop_integrity_guards
.\test.ps1 -Suite Commands -CaseFilter cmd_preferences_dialog_confirmation_apply_cancel -Interactive
```

For later steps run the decision mirror, repeated decisions, Recycle, archive, Commands, Compare and provider cases. Check keyboard, screen reader, narrow layouts, high contrast, bidirectional paths, 100–300% scaling and `cs-CZ`, `fr-FR`, `ja-JP` and `sk-SK`. Use the approved [test harness](../../Testing/Testing_SelfTests.md) and [performance procedure](../../Testing/Testing_PerformanceValidation.md).

Use the collected decision replay when the disk-full cases are paused. It covers capacity, Skip,
Cancel, Retry on locked files and the Local folder comparison. The full collection case exercises
destination halts including disk-full.

**Each change** updates its owning contracts, code, tests, resources and user guides together. Alongside the contracts linked above, check [commands](../../UI/UI_CommandMenuKeyboard.md), [Preferences](../../UI/UI_PreferencesDialog.md), [FolderView](../../UI/UI_FolderView.md), [FolderWindow](../../UI/UI_FolderWindow.md), [Find](../../UI/UI_FindFilesWindow.md), [Compare](../../Core/Core_CompareDirectories.md), [cache](../../Core/Core_DirectoryInfoCache.md), [localization](../../Core/Core_Localization.md), [plugin API](../../Plugins/Plugins_PluginAPI.md) and [VFS](../../Plugins/Plugins_VirtualFileSystem.md) where affected.

**Keep I69 open** until both tiers have evidence tied to the tested revision, PrePush and Full qualification on x64 and ARM64, and updated `Specs/NormativeConsistency.json`, `capabilities.json` and `docs/`. Finish follow-ups or record their accepting owner before [closeout](../../README.md#plan-lifecycle).
