# I71 desktop and owned-volume replay

The test-enabled x64 Release build from merged `091bbe548a096e7bccd5d48b4a11588537729735` completed with zero warnings and errors. The isolated I71 worktree used build receipt `b054b12ed78b54f70fb212c47547d8eae4a31234bc3208fb99b440af380be1d7` and source snapshot `fcd0737e50309038ad7ca3c7ac2cb31b73b61994972150a4313e4e7cb8de84be`. The receipt file's SHA-256 is `7d5211f9a68cb0d42d8665e00276299c47cbf91956bcaac3f536b650f16f5c89`. The application and Local provider hashes are `7581e52dfe366d55e19635548b677d391478e23f21def31957095fc059bf95ae` and `586e3e6b41059e51bf4623e587d366abc724c8b857877c0026b9c31f104f0f94`.

## Desktop replays

Each exact Commands filter ran under the desktop lease and reached its case body. All four passed with zero skips and zero disk audit issues. The `20261228T100022Z-72360-3523fe93e10e49358a92e7e6fa447bac` batch also had a clean audit. Its `replays.json` SHA-256 is `788ec5567c153ae4bf7cbcb47ae09e67483f28c1c0a928477df0c82e2596864b`.

| Commands filter | Case time | Run ID | Native result SHA-256 |
| --- | ---: | --- | --- |
| `cmd_pane_createDirectory_prompt_enter_and_escape_route_ok` | 235 ms | `20261228T100024Z-12896-905c7fac1d7a48919f448aff375849b0` | `ea15c4ae180daf87c5d585eba60cc9c54ab9401159dd8b82dcbbc0360b6d8e9a` |
| `cmd_pane_find_dialog_action_buttons_activate_expected_commands` | 2,254 ms | `20261228T100108Z-45188-97ddcd83ab8949329929a52fde2ecf36` | `82d3ad0cd2c3d0ec25d3a76c80c830c7e1e0346a21f015efa5a9dfd5c8e11881` |
| `cmd_app_compare_keeps_navigation_shell_stable` | 510 ms | `20261228T100153Z-64788-b454dc9012c546e287b6b0a3427bb641` | `197baa3b38b395ea61a6cf2ced3e1fdae0b1e4b0bb669e4386b8f5c727598456` |
| `cmd_viewer_space_same_instance_reopen` | 797 ms | `20261228T100246Z-60584-0412c538161a45d08e0aea3f34437d1f` | `b73155b948c96c304bdf674669e4682dc88453090753313725ce4c6252b97213` |

## exFAT byte readback

In `20261228T100332Z-76980-6055e9c55a934d31ac08ce3f6e1bd447`, the unelevated app reported `2 copied` to the fresh exFAT VHDX. The observer read back all 4,294,967,296 bytes. The original and destination independently produced SHA-256 `ca4f2638b6354a0ee758c80e37874c88441724a574d325e9308e0b095760bb99`. The 25-byte sibling also matched on both sides. The destination contained exactly the two expected files, with no stage or partial output. The archived `Volumes-results.json` SHA-256 is `af911669acb022e21b6601f613e9d70025093e0879f143883ab2288e27c39c03`.

## Mounted NTFS admission

The same run measured all six mounted routes at 1, 128 and 4,096 roots. All 144 mounted samples preserved the exact bytes and BLAKE3 inventories after Cancel. The native trace confirms the exact owned NTFS volume GUID, distinct Local endpoints and mixed-volume partition membership. The 30-minute driver deadline interrupted the later built-in loopback Copy controls at sample 525, before the native case could publish its terminal verdict. The archived interrupted trace SHA-256 is `fc62079f79d1c81571bea8f0f77552467c57484920cc42713affc0fcb68b32f1`.

The fresh NTFS-only fixture in `20261228T103451Z-60476-6fa76463536a4953b2dd8d8c48bc4f22` used the focused 1,024-root selector in `FileOps_AdmissionBaseline`. The native case, setup and cleanup passed with zero failures and zero skips. All 48 mounted samples preserved their exact byte and BLAKE3 inventories after Cancel. The case exercised Copy and Managed Move in both directions and both mixed-volume routes. The desktop observation recorded zero owned foreground transitions. Native `results.json` and `trace.txt` have SHA-256 `1e618835816aec4904ee941f68842dca1a33771033957bb13d64ac070e7e9c50` and `35824f79d3317ea3f0766bb28f939b6b62fd38ff466031ab3b413efc907960cc`.

| Mounted route | Measured samples at each root count |
| --- | ---: |
| Local to mounted Copy | 6 |
| Local to mounted Managed Move | 6 |
| Mounted to Local Copy | 6 |
| Mounted to Local Managed Move | 6 |
| Mixed-volume Copy | 12 |
| Mixed-volume Move | 12 |

## Teardown and scope

The elevated helper provisioned only the disposable VHDX files in the marked `D:/RedSalamander.Perf` runs. The application and both filesystem checks ran unelevated. Both runs reported zero disk audit issues and zero disk teardown errors. Windows reported none of the three test volume GUIDs still mounted. The interrupted alternate-volume scratch was archived under the original run ID in the marked `C:/RedSalamander.Perf` workspace.

The live SMB disconnect, remaining Tier 1 work, Tier 2 provider checks and Full qualification remain open.
