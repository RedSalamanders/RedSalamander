# I69 retained Cut through UI Automation

## Reproduction

On Windows 11 build 26300, a local NTFS Move had one skipped collision and one moved sibling. A separate Windows UI Automation client invoked **Cut retained items again** from the expanded card's **More...** menu. On production x64 Release at `46dd84d81e9bd30afda06d074ba4d6d2729c321b`, the flyout closed and the clipboard stayed empty. The isolated application exited with a crash dump.

The instrumented Release replay selected menu command 8 and reached source-pane navigation. Both dumps contained a Direct3D 11 `_com_error` with HRESULT `0x80004005`. Symbols placed the synchronous repaint at `ExecuteInPane → UpdateWindow → NavigationView::OnPaint → D2DHdcPaint::Session::Begin`. The address-bar paint began before recovery reached clipboard publication.

Retained-source navigation now lets the pane paint through its ordinary window messages. Recovery still rebinds each retained identity before publishing a new Cut.

## Fixed x64 Release

The production x64 Release build had zero warnings and errors. The source snapshot `2b2b91b4e3e69b0345ca2c3a6ae8721f09193796298807b0e45e4824abf235bc` is based on `39776167f086e92fd15693c61a7c51a90b68e384`.

| Build identity | Value |
| --- | --- |
| Receipt ID | `6256a94e78f33e60b4ba85ad7611cda26f05483329ce8c2ffe0cfa20b8478073` |
| Receipt SHA-256 | `8791c42152aa34e1fa72e8c63e27d00f80f18a35aad09bba2e5d2ec821531d11` |
| Executable SHA-256 | `63d33ddb55c0f0ea71e983704cf29940f8038646b11a0cbd269e0faf8c41bba4` |

| Input | Result | Clipboard sequence |
| --- | --- | --- |
| Out-of-process InvokePattern | Passed | 1440 → 1443 |
| Mouse click | Passed | 1455 → 1458 |

Each replay preserved both versions of the skipped conflict and moved the independent sibling. Recovery published one new Windows file drop with the Move effect and only the retained source. The pane received focus, the app exited with code 0, and the runner verified restoration of the saved clipboard formats byte for byte.

## Archived runs

Raw evidence and the exact diagnostic symbols stay in the marked sandbox's `evidence/completed-runs` archives.

| Run ID | Outcome | SHA-256 of `Clipboard-results.json` |
| --- | --- | --- |
| `20261223T173744Z-46576-ed1eb2d2914c4708b7d023888cade681` | Baseline crash | `70e03fd945ffbf03630e65e3b8c98746857452eab3cf771c7360f5b7d0d234ad` |
| `20261223T174704Z-31872-bd0bf6f5e971445ba35e78af409c5fbb` | Diagnostic crash | `70069c60f467ee37186d6a7073b167df27be8822cfe2fc3d06596334aa22a376` |
| `20261223T180435Z-78776-ad16eb48741847679b05c3aa0bc1e439` | UI Automation passed | `b5c5face1f89b79e47841098b1e0827c0f7e459978a1dda71e186439fbcdcfcc` |
| `20261223T180511Z-66120-ac3d43dfa641424ca02e757b005d4a1d` | Mouse passed | `4a305ea6ff03ed0f7af80d19d0c10a4d814316c17c6fc693b65fd9c4f81afc95` |

Full qualification remains open.
