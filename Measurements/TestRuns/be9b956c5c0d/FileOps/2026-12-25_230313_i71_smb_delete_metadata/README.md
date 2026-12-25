# I71 SMB Delete metadata checks

Base revision `be9b956c5c0d2f9d4cdfcae512d6458a46ffdfaa`. The reported Recycle refusals returned `ERROR_NOT_SUPPORTED`, followed by explicit permanent Delete consent and `delete.recycle.identityChanged` (`0x8007051A`). Another file in the same folder completed the same fallback successfully.

Metadata probes on the two affected files used no-follow and no-recall opens without reading the data or requesting a disposition. `FILE_READ_ATTRIBUTES` produced two creation timestamps with an equal legacy file index, size, attributes and last-write time. `DELETE | FILE_READ_ATTRIBUTES` produced a consistent creation timestamp with both the probe's full sharing and the final check's read sharing. Both files reported online SMB 3.1.1 and rejected `FileIdInfo` with error 87.

## x64 Release verification

Test-enabled build completed at 22:11:54 UTC with 0 warnings, 0 errors and 195 attested outputs.

- Build receipt `9b8797294000fef385b8b2640743abe3b38cfffc9e8c0b6726096a4cc8ea4b2e`
- Source snapshot `5b7579430124f5e886b4dc3f10993d3b437baa53fdbb5d4d80df1c2ab99c522a`
- Receipt file SHA-256 `FC22EC62AEAF80C32EC184FE760B8ABC8C0714C7EF45A12DC1FE7846B883A263`

```powershell
pwsh -NoProfile -File ./build.ps1 -Platform x64 -Configuration Release -EnableTests -Rebuild
pwsh -NoProfile -File ./Tools/Run-AllTests.ps1 -Suite FileOps -CaseFilter <case> -NonInteractive -SkipBuild -Platform x64 -Configuration Release -TestRoot 'D:/RedSalamander.Perf'
```

The focused checks use disposable test fixtures. The NAS case controls the Recycle refusal on a legacy temporary filename on the registered SMB export. It verifies delete-access metadata sampling before consent, the file's presence at the question and its disappearance after approval. The same run refused deletion after a last-write change, reuse of the selected name, folder membership growth or replacement of a file by a folder. The changed items survived in all four controls.

| Case | Result | Archived run |
| --- | --- | --- |
| `Delete_NasFileIdInfoUnsupportedByName` | 3 passed, 0 failed, 0 skipped | `20261225T221203Z-57380-d5ec897dcb80482595077b5dc39246b1` |
| `FileOps_SmbRecycleRefusal` | 3 passed, 0 failed, 0 skipped | `20261225T221312Z-72104-d048b81caab84eb18317e08d8f649ebf` |
| `FileOps_IdentityInterlockWaiting` | 3 passed, 0 failed, 0 skipped | `20261225T221355Z-38960-d4702524e8c64f8fb97028cdb1e67063` |
| `Delete_IdentityLessPinnedTreeChangedEntry` | 3 passed, 0 failed, 0 skipped | `20261225T221450Z-50260-c6135582e53e4920a3938a1fb10447f8` |

Each run used the same build receipt and completed with zero disk audit issues and zero pending interactive entries. The filtered runner recorded repository qualification as `NOT EVALUATED`. Spec inventory, changelog and diff whitespace checks passed.

Both C++ files in this change match the archived source snapshot for all four runs. The evidence and I71 checkpoint wording were finalized after the build.
