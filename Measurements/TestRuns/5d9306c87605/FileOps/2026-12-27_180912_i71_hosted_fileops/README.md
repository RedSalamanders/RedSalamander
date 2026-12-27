# I71 hosted File Operations failures and x64 Release replays

The existing [hosted Release run](https://github.com/RedSalamanders/RedSalamander/actions/runs/51977848037) at `5d9306c87605e29f32ed9016a95d6271fe53f721` failed the same four File Operations cases on x64 and ARM64. The Commands provider-path confirmation case failed on both. The downloaded x64 workspace snapshot identifies the same clean Git head.

The local replays used the test-enabled x64 Release build, the marked NTFS sandbox, and the same exact case names. The File Operations reproductions used the desktop lease with activation blocked. The related Commands case ran under the approved foreground lease.

```powershell
pwsh -NoLogo -NoProfile -File ./build.ps1 -Platform x64 -Configuration Release -EnableTests
pwsh -NoLogo -NoProfile -File ./Tools/Run-AllTests.ps1 -Suite FileOps -CaseFilter Phase10_MetadataPreservationAndSourceRetention -SkipBuild -Platform x64 -Configuration Release -TestRoot 'D:/RedSalamander.Perf' -AllowAlternateVolumeTestRoot
```

Use the case names below with `-CaseFilter`. Select `-Suite Commands` for the confirmation case and add `-NonInteractive` for the seven Tier 1 controls listed below. Run archives are under `D:/RedSalamander.Perf/evidence/completed-runs/<run-id>/artifacts/selftest/last_run/`. The digest column identifies the applicable suite's `trace.txt`.

## Baseline

The unchanged test-enabled x64 Release build used receipt `7aa9d78564e7782e8490e9e21581b7ca24999ff4c1d33cb59873a1f8fe714642` and compiled with zero warnings and errors. The five case failures below each completed with zero sandbox audit issues.

| Case | What reproduced | Local run ID | Trace SHA-256 |
| --- | --- | --- | --- |
| `FileOps_ConflictMessageText` | Issues showed the specific French Recycle outcome text while the assertion expected the generic unknown result. | `20261227T180912Z-71704-dd59d60916e048bbb43e8a0a07ce6fb6` | `8407F102B4CEF022357AE3543D6872D5902516AA4757B2C9D31BA509E5B8AAA6` |
| `FileOps_DecisionMirrorConsecutivePrompts` | The three-question flash and status witness passed. The matching-name fixture then expected a fresh question for an identical comparison after checked Delete source. | `20261227T180952Z-30184-f1852647c4aa4f24864f679289a34aa1` | `326C4E6C2257DFF844CA79AE6B3010326AEA7C2A05F20BD18385C62EF3CAB6FD` |
| `Delete_IdentityLessSharingAndInterlock` | A by-name Delete reached consent for the exact path held by a Recycle task. | `20261227T181045Z-7304-0a86654494f04e47a15a33c4c75eeb23` | `6A533D964F33E54969951D2B3BA15221CEFF5A1E33F93E120B11468596506370` |
| `Phase10_MetadataPreservationAndSourceRetention` | An unexpected metadata-loss question kept the first Managed Move waiting until the case timed out. A read-only observation of the owned test window located the question while the 512 KiB hidden sparse payload was still staged. | `20261227T181226Z-80528-00f0b79baa8e41fb8e92736c5fd0c232` | `57E2E02EB83A6280C8A1A86E090F454DEFD258BA46AD7CF2DF18E0BE452E5208` |
| `cmd_pane_fileops_confirmation_provider_paths` | The mixed file-and-folder case expected the first file. The qualified locations share a parent and the formatter displays that parent. | `20261227T181723Z-47956-e64216dab1f246b0b576ccf9dc1a5d58` | `368401DFD2CB2FF8BE46C7C540B17CB5BA81CD825EBD030CEA4E0B602E5CBBFF` |

The first local Commands attempt `20261227T181136Z-51712-c33dac7f17fb4dc7bf7b6138a9bd8892` stopped before the assertion because Mouse Without Borders owned the foreground. The recorded retry after the desktop handoff reached the same mixed-selection assertion as the hosted run.

## Corrected x64 Release

The build compiled with zero warnings and errors. Receipt `ed4489a88d1916a539c3d8bd74b1776616a364b7611b639eccaae41f28d21c82` binds source snapshot `0fa3c439e8eed8ac1709f3b3a8b5ae15cf41ba986988a00e8a6dbed4e4dde3e3` over the same base. Receipt file SHA-256 `0ED11F9E208AE44C9A21FDDB6935C26B332F7B8C377E631F9E217AC1F68F5433`.

- The guarded SMB stage used its retained writable file handle for metadata streams. This preserved its existing share mode through finalization. The metadata case verified both named streams, the exact last-write time, hidden and sparse attributes, and source removal. Its injected loss cases exercised retained-source and Cancel behavior. [Win32 reopen contract](https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-reopenfile) · [Win32 metadata write contract](https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-backupwrite)
- A by-name Delete of the path held by Recycle completed with `ERROR_BUSY` and no consent question. Sharing Retry and refusal when the item could not be opened also passed. The registered SMB control verified that unrelated siblings, a staging name, and a directory could finish while a Copy held another selected item.
- The Issues fixture now expects the published Recycle diagnostic in both languages. The mirror and card fixture uses three distinct date relations and checks that the direct checked decision asks again on a different comparison. The Commands fixture verifies the qualified common parent for mixed selections.

| Replayed case | Local run ID | Passed / failed / skipped | Trace SHA-256 |
| --- | --- | --- | --- |
| `Phase10_MetadataPreservationAndSourceRetention` | `20261227T183036Z-64552-18e6168a447e40a1a18623e2afffd3ca` | 3/0/0 | `E8A888224C758DFE997CB4086D049AED2640AC5481A275F20C7C246C1A0F22E6` |
| `cmd_pane_fileops_confirmation_provider_paths` | `20261227T183115Z-16348-83e5be25cbb94ea18dc92f89442099c2` | 1/0/0 | `C1CF113BF0229FBC45F671EDC40A1340D05ACAC80DDF154B8681D9A76D9824DB` |
| `Delete_IdentityLessSharingAndInterlock` | `20261227T183155Z-65388-72f8fa93b27143a381458067259c5801` | 3/0/0 | `BD9EFEC56A44C61700D216BA73DEE537F56B85A7F972055E41CE70711BDCC51F` |
| `FileOps_ConflictMessageText` | `20261227T183236Z-57408-1df6cfeeb98041df90e1d2ad4469aa21` | 3/0/0 | `CAC44BD963362FAC66CB6FFB7BC1AD154004002BF700B1446354FF9849A2EDF1` |
| `FileOps_DecisionMirrorConsecutivePrompts` | `20261227T183313Z-83868-abb6714d0a9343d797391737b840c0b7` | 3/0/0 | `D49D87DFBFFA695D85C634FE5ACE207F5860D15BD243E0A87EAD6698B9D292DB` |

| Tier 1 control | Local run ID | Passed / failed / skipped | Trace SHA-256 |
| --- | --- | --- | --- |
| `FileOps_RepeatDecisionContracts` | `20261227T183412Z-72104-550a861903f74488a54f59609193b5bc` | 3/0/0 | `EBE7B8C795012C60CBFCBBFB4CACD0FBDF2DA98767FD6F595A9D84467CA1C5F3` |
| `FileOps_CollectedCollisions` | `20261227T183454Z-28980-11a219ce3c1844fbb5e1c35cd45a46f9` | 3/0/0 | `1BF2E09FE050A094F9041A4902BCFBDB85E37AD29E3248F5DCC7A5EC9E03FBD5` |
| `FileOps_IdentityInterlockWaiting` | `20261227T183835Z-78192-249482159c4441a98e9409b4484c7786` | 3/0/0 | `DACE49944B9BEA9900FA5682CDAD3D8755831DF7F52E157827F265AF8CFCE7CC` |
| `Delete_NasFileIdInfoUnsupportedByName` | `20261227T184006Z-81196-604918ec0f194c6fa78448c1f59c7427` | 3/0/0 | `E56954A8DDAFBCF418A72C2BFCC42765C94967588F52A54E447F8BD78858BB48` |
| `FileOps_SelectionShapeSmb` | `20261227T184054Z-72436-aca7d09571f842f9b2261785d5d4a288` | 3/0/0 | `F319EF27CE3D8E2F63FB54DC23B56E1E45B0D69A39531EC95E9715A4869F3DFE` |
| `FileOps_CrossVolumeMoveAclCleanup` | `20261227T184224Z-68512-8232a2adf7704227a1bd6ff2793d6f48` | 3/0/0 | `07B23C182DFEC82D519A65F6EC3579892BA17F0B1AD656E5EC7216884A5DA988` |
| `FileOps_ChangeAttributesOutcomes` | `20261227T184304Z-51464-5318fcf0e1fa4078a265848071f74ee9` | 3/0/0 | `9A47638C8B482F5CFE5B6810DB0BBE472659B92BA5CE5E02E5556E3A87DCF75B` |

The File Operations counts include setup and cleanup. The 12 named cases passed with zero failures, skips, or sandbox audit issues. The runner's repository verdict was `NOT EVALUATED` with exit code 2 for each focused invocation. The broader Tier 1 checklist, provider sign-off, native ARM64 and hosted qualification remain open.
