# I69 x64 Release desktop checks

The checks ran on Windows 11 build 26300 with disposable NTFS files in the marked test sandbox. They used the production x64 Release binary built from `46dd84d81e9bd30afda06d074ba4d6d2729c321b`. The test process used an isolated profile verified through the Windows known-folder API. The operator approved use of the desktop and real clipboard under the interactive lease.

Build receipt `0d5886761b87da1efc9cf9ce3da43fc81896134efee9467e5a4c483259d0a9c9` has SHA-256 `17b3d0ed0e0548431f15d0b6267f69045b01f3d5b4c2be8b1c69122ffc1d2cf3`. The executable matched the receipt at SHA-256 `919df0d21c80425199f5b25c830c907a5409626f71a529c78e5c235a302b16b1`.

| Live check | Result | Observed outcome |
| --- | --- | --- |
| File Explorer F2 Rename | Passed | Escape preserved the original. Enter committed the new name and preserved the NTFS file ID, bytes and last-write time. |
| RedSalamander F2 Rename | Passed | The same assertions held. F2 in the other already-open pane showed the new name after switching panes without a manual refresh. |
| Explorer Cut and RedSalamander Paste | Passed | Cancel preserved the source, empty destination and Cut sequence. The second Paste moved the file once and consumed the Cut. A third Paste opened no Move confirmation. |
| Clipboard replaced while Paste confirmation was open | Passed | Approval left the source intact and destination empty. The later text survived byte for byte. The product log recorded `clipboard.move.consumeFailed` with `0x800704D5` on the captured source and destination. |
| Mixed Move with Skip and explicit recovery | Passed | The sibling moved and both versions of the conflict kept their contents. The consumed list was empty until a mouse click on **Cut retained items again** published a new Windows Move drop containing only the skipped source. |

## Local evidence

The raw archives are under the sandbox's `evidence/completed-runs` directory. The digests bind the driver results in each run's `artifacts/i69-desktop` directory.

| Run ID | Result file | SHA-256 |
| --- | --- | --- |
| `20261223T083534Z-69232-245e514ebbb14712a812eb8db5582baa` | `Rename-results.json` | `61f390fb11a6e878560a939b9696d6aa6925eae265514377101977252582ebe4` |
| `20261223T084027Z-45420-ef2f58a29efe44abaeb01f76a7178dbf` | `Clipboard-results.json` | `414bbbb3b215f06481cef0567a1019339df5901f3ae766fee5dd3302bb7de60d` |
| `20261223T084227Z-12480-35931682e4cc442382d2fb17cca98c72` | `Clipboard-results.json` | `16e93622c6c68cf9988ad32f534abc740cd4e280e110f4ab59c69b935fc4009b` |

The first confirmed clipboard run passed the Cancel and replacement checks. Its UI Automation invocation of **Cut retained items again** produced no matching file drop within the driver's observation window. The mouse rerun passed the same recovery scenario. Live UI Automation activation of that menu item remains open.

An earlier driver attempt reported `CLIPBRD_E_CANT_CLOSE` while restoring the clipboard. The two completed clipboard runs verified restoration of the state they captured at entry. Broad paired Explorer timings and Full qualification remain open.
