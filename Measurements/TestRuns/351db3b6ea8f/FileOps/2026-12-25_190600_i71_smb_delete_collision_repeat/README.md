# I71 SMB Delete and Move collision repeat

## Initial x64 Release run

The test-enabled build had zero warnings and errors. Its receipt was
`1a3611e27f4c69584e7395910d553f434a7c478b26eeb0f19db2e3ab4a3f7e0a` with source snapshot
`cb74188fcea5d93451a1a6c6b93f72a50e4c4c823b5675056dcb61074afe8a6f`.
All four focused runs used the marked D: root and reported zero disk audit issues.

| Case | Result | Archived run |
| --- | --- | --- |
| `Delete_NasFileIdInfoUnsupportedByName` | Failed | `20261225T193008Z-61468-fb2799c3ac2f44a5afc55978325549a8` |
| `FileOps_IdentityInterlockWaiting` | Passed | `20261225T193104Z-74820-3b16c1a754894bef807fc0090638b116` |
| `FileOps_RepeatDecisionContracts` | Passed | `20261225T193206Z-77156-ed53410afad14661bd68063f05e6e714` |
| `FileOps_ReviewRemediationContracts` | Failed | `20261225T193258Z-68920-3db86b2269e54733b72a2d404d7665b3` |

The SMB trace recorded two active operations after admission. The live output guard then prompted
for an unrelated item and held the Delete batch. The follow-up applies the verified-path comparison
to the selected item and indexed publication.

The Native Move fixture expected one recycled file from a checked answer and observed two equal
size-and-date collisions removed with one question. The fixture now checks both the unchecked
single-pair action and the checked repeat against source and destination inventories.

## Verification after the live output guard change

The zero-warning, zero-error build used receipt
`2da69f1ecc11b5e7beaae33921f5bc6bb4dea05fbf9d1cd2bae74e59c7af96db` and source snapshot
`1edf0b9e2de3fca1ee977f5295babb4d43c247fcb405d9a9c13a0ae39fdccfcb`.

| Case | Result | Archived run |
| --- | --- | --- |
| `Delete_NasFileIdInfoUnsupportedByName` | Fixture crashed before verdict | `20261225T194219Z-66628-a48ca50f195947f7b2c0ebd080095dff` |
| `FileOps_IdentityInterlockWaiting` | Passed | `20261225T194305Z-71520-513dc4975fad47eab6ee999aa67c52ac` |
| `FileOps_RepeatDecisionContracts` | Passed | `20261225T194407Z-65580-fdbdf4ba538640c59ae428287d633dc0` |
| `FileOps_ReviewRemediationContracts` | Passed | `20261225T194457Z-67400-c76302fb9fca4d31b98df334c83379fe` |

The failed run's archived dump and matching Release PDB resolve `0xE0445855` to
`DxUi::Failure::Terminated`, with `std::filesystem::_Throw_fs_error` and
`std::filesystem::exists` under the fixture's `PumpMessagesUntil` predicate
at `FolderWindow.FileOperations.Tests.IdentityLess.cpp:1704`. Its provider trace was
in the successful by-name child-disposition path when the fixture queried the folder.
The fixture now uses the non-throwing existence check and waits for absence without
a status error. The initial failing verdict stays in the archive.

## Live publication control

The zero-warning, zero-error build used receipt
`ffc68f43aad03132078834c7c218bc8911831575681bc0e913d567aeed1a654e` and source snapshot
`d0c633809c7f8a5ded8ab971fb2a8ca961e4c68519740d7fe398f1bfdc82ea03`.

| Case | Result | Archived run |
| --- | --- | --- |
| `Delete_NasFileIdInfoUnsupportedByName` | Fixture expected the overlapping output to be deleted | `20261225T195631Z-51192-3178ab07c3a848e2abd8cffc16aa23d7` |
| `FileOps_IdentityInterlockWaiting` | Passed | `20261225T195749Z-4116-9db2c8a6ca204e46bb05ace4080f2fe0` |
| `FileOps_RepeatDecisionContracts` | Passed | `20261225T195848Z-47340-5f60d004fa61408f9cca63643cc64ca6` |
| `FileOps_ReviewRemediationContracts` | Passed | `20261225T195937Z-58536-cd4febcad26a433d8cfbc77f16d48e78` |

During the publication pause the live Delete removed the unrelated file and folder.
The overlapping file waited, then the provider returned `ERROR_REVISION_MISMATCH`
when the final corroboration differed. The archived task log records success for opening
the output and refusal on comparison. The fixture's original expectation that this output
could be deleted failed. The revised fixture pauses Copy after workers have finished
data and metadata writes, while Copy still owns the output claim. It also checks an
unrelated legacy temporary name and preserves the confirmation recheck for items that
are already ready to delete.

The worker-quiesced control used receipt
`14e300f393f0a085ef535dec0f661a91e2c229cd45d9de8e5822b954e9e8e0eb` and source snapshot
`e259ec71c3a75f6ae049cf266ffd7b63f23c953f8c22bf4699d815d3b4723b82`.
Run `20261225T200930Z-76888-f3f4f43feefb46cda368ce393607b66b` again removed the
unrelated file, legacy temporary name and folder. The share still reported different
corroboration on opening the newly published file for Delete. The file stayed in
place. The fixture failed its expected-success assertion for that path.
The interlock, repeat decision and review remediation cases passed in
`20261225T201048Z-63756-789d31ebc42f4fe1a5e3806440225fe4`,
`20261225T201149Z-11208-ba93c16d77884f5d879e971529d7fa6b`, and
`20261225T201238Z-75412-e09a9b2d065544ce932ca61ad736610b`, respectively.

An alternate fixture used the pre-existing source of an SMB-to-SMB Copy as the
overlapping item. The share refused that Copy with `ERROR_NOT_SUPPORTED`
before publication in run `20261225T202229Z-11384-7247305f2ce94121ac106c02f0675d19`.
That run used receipt
`0a921b0d54725c6fb6129d88ea35ff711077f20fd81b3a9412b86813717ea435`
and source snapshot `f724dc063c9c29a9bb7e700872fbdef58fa3ade46817050cbe45b44e851e6ad4`.
The interlock, repeat decision and review remediation cases passed in
`20261225T202327Z-77452-959e823cca45400e95b6d0efa6795ec7`,
`20261225T202430Z-23508-2273ab8e3608491cb2b74a38d511e2e5`, and
`20261225T202520Z-19116-c794e74f6f714ae0b306e2a0dbbb8721`, respectively.
The same build passed `FileOps_SmbRecycleRefusal` in
`20261225T202738Z-56892-795d3b1c670448488bdeaa306ce28374`, including SMB-only
and mixed Local/SMB selections.
The live witness returns to local-to-SMB Copy and changes the held output's
last-write time after Copy finishes and before Delete rechecks it, giving the
capability-independent expected outcome of retaining that file.

## Final focused x64 Release verification

The test-enabled build completed at 20:36:06 UTC with zero warnings and errors.
It attested 195 outputs on base `351db3b6ea8f40b030f7191e5ad5cf6e9dff5e86`.

- Build receipt `2b15bd10f07b4d6b06cb972b5ae622f35ad672ab33c1505beba4bceb486ad9af`
- Source snapshot `01f41f2a0490de3654d44a2be1ef2d430e9411d78d0cdeaff9efa87b0e230861`
- Receipt file SHA-256 `E201B10674F05C314A47FF0DA227258F63217066A83CCE726F1820997D403127`

```powershell
pwsh -NoProfile -File ./build.ps1 -Platform x64 -Configuration Release -EnableTests -Rebuild
pwsh -NoProfile -File ./Tools/Run-AllTests.ps1 -Suite FileOps -CaseFilter <case> -NonInteractive -SkipBuild -Platform x64 -Configuration Release -TestRoot 'D:/RedSalamander.Perf'
```

| Case | Result | Archived run |
| --- | --- | --- |
| `Delete_NasFileIdInfoUnsupportedByName` | Passed | `20261225T203611Z-73608-6bd893b535d1452a9e76bfd3bb338d20` |
| `FileOps_IdentityInterlockWaiting` | Passed | `20261225T203700Z-65160-310b6d0ab14042cb967889b78f505532` |
| `FileOps_RepeatDecisionContracts` | Passed | `20261225T203756Z-5008-0da44c1cff8946d0b85226418501cd1b` |
| `FileOps_ReviewRemediationContracts` | Passed | `20261225T203843Z-77116-f9eeaa561f8047f9869fe8f8c2fbf545` |
| `FileOps_SmbRecycleRefusal` | Passed | `20261225T204054Z-66676-e89409aa44294e569d287fb4de63ad31` |

Each filtered run has zero failed or skipped records and zero disk audit issues.
The runner used no desktop lease and reported repository qualification as
`NOT EVALUATED`. The spec and changelog checks passed.

- During a real local-to-SMB Copy, a single Delete removed an unrelated file,
  a legacy temporary name and a folder. The overlapping output waited. After
  Copy released the claim, the fixture changed the output's last-write time
  and Delete refused it with `ERROR_REVISION_MISMATCH`. The output and Copy
  source retained their payloads. The same run refused metadata drift, path
  reuse, folder membership growth and a replaced item of a different kind.
- The Native Move fixture used one checked answer for two equal size-and-date
  collisions and verified both removals and both destination files. The
  unchecked control asked twice. Managed Move asked once for two equal pairs.
  Its mixed comparison had four prompts covering six pairs, removed the three
  matching originals, and kept all three originals whose comparisons changed.
- The SMB-only and mixed Local/SMB Recycle cases offered separate permanent
  Delete consent after the SMB refusal. Skip preserved the SMB files and the
  mixed selection verified the Local Recycle result.

## Pull request x64 Release rerun

The compiler-free PR formatter changed spacing in three source files. A clean
test-enabled x64 Release build of commit `84dcc01fa82d6c800cf43c00e64ded7c2ff3e995` passed with zero warnings
and errors at 21:06:50 UTC. The build attested 195 outputs.

- Build receipt `57051b7c3716d1d4ed91caf18c28f7e7fe0ed185bbb2d5b6cf1497e3c0174fe1`
- Source snapshot `206c02a2c02d458ecca49fd0c282178c7a353219cc77a9a7f863d60f8cf74976`
- Receipt file SHA-256 `6CFB4C478CB42A764754CCB4E8174EEADF6894B3EE46B11590B203885CD5C19B`

| Case | Result | Archived run |
| --- | --- | --- |
| `Delete_NasFileIdInfoUnsupportedByName` | Passed | `20261225T210656Z-45524-5e6047696d124969ae718b8158915a2f` |
| `FileOps_IdentityInterlockWaiting` | Passed | `20261225T210744Z-57404-b899021f210e4fee9de4bcdae672c2b0` |
| `FileOps_RepeatDecisionContracts` | Passed | `20261225T210843Z-70104-657908d4f18b43b78558814df3d5045e` |
| `FileOps_ReviewRemediationContracts` | Passed | `20261225T210930Z-37040-a885dd8d78604a88a6926109e052c412` |
| `FileOps_SmbRecycleRefusal` | Passed | `20261225T211141Z-55388-2731732a990e4ae6b84c379a8bef6e5b` |

Each filtered run has zero failed or skipped records and zero disk audit issues.
The live SMB case again verified concurrent removal and preservation of the
changed output. Native and Managed Move verified matching checked decisions and
fresh prompts for changed size or date comparisons. The delivery scope remains
the five focused checks and compiler-free validation. I71 tracks the open
qualification checks.
