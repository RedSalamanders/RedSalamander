# I71 merged-main cold popup and cross-export Move

Built merged `main` at `3a1f2286973178144c09bc8633cb4d42803f792b` in the I71 worktree with `build.ps1 -Platform x64 -Configuration Release -EnableTests`. The build completed with zero warnings and errors. The timing and desktop checks used the same successful x64 Release receipt.

| Build evidence | Identity |
| --- | --- |
| Build receipt | `1c4f0eddba4e6ac4f623942e77919c216988833b1cdfd4a18668bd02f9aef22e` |
| Source snapshot | `2adf250d844cb838b89240a7757a774bff1404bc6ca1ea4850823b76b1c2db8c` |
| RedSalamander.exe SHA-256 | `f1943bae5499380553055b0689ceb147c1b296b4c78ada7655c1b0f2671855e3` |
| Local FileSystem.dll SHA-256 | `e07cdd0ca7840a3fc66dda149eec4ba63474522abf19705d5c86c8647c489739` |

## Cold and warm popup timing

Ran the no-activation `FileOps_PopupIdleCadence` probe with `REDSALAMANDER_FILEOPS_READY_TO_VISIBLE=1` in five processes, with 48 cold and 48 warm Local Copy questions in each. Cold starts with no popup. Warm starts after the existing popup has a displayed frame. Each question accepted Skip and preserved both payloads. The five processes completed with 15 native passes, zero failures or skips, and clean sandbox audits.

The bounds use the worker-ready timestamp and the displayed DXGI refresh. A later matching frame bounds the time of the first actionable frame. All 480 questions had aligned display confirmations, including 162 first-frame confirmations in cold mode and 182 in warm mode.

| Run start UTC | Cold p95 bounds (ms) | Cold 50 ms target | Warm p95 bounds (ms) | Warm 50 ms target |
| --- | --- | --- | --- | --- |
| 19:41:56 | 43.951–54.737 | inconclusive | 39.840–41.077 | met |
| 19:42:24 | 40.935–51.307 | inconclusive | 34.647–40.753 | met |
| 19:42:52 | 40.595–43.560 | met | 31.178–37.980 | met |
| 19:43:14 | 38.285–50.988 | inconclusive | 38.265–42.851 | met |
| 19:43:39 | 38.381–47.230 | met | 29.032–46.927 | met |

At pooled rank 228 of 240, cold p95 was bounded at **40.595–50.611 ms**, making the merged-main target inconclusive. Two cold processes met 50 ms and three were inconclusive. Warm p95 was bounded at **34.770–41.485 ms** and all five warm processes met the target. The pre-merge pass remains recorded on its own build receipt.

## Cross-export Move and same-object alias refusal

The desktop pair used disposable files in the marked D: and C: sandboxes under the interactive lease. The Windows SMB loopback Move from `\\127.0.0.1\D$` to `\\127.0.0.1\C$` passed. The two exports resolved to distinct volume IDs (`DE56EB7A56EB5237` and `123C2D553C2D355F`). Move removed the source, delivered identical bytes, preserved the existing destination anchor and left no staging files.

The Move between `\\127.0.0.1\D$` and `\\localhost\D$` aliases of the same file was refused. The Issues pane showed “The source and destination refer to the same item. Choose a different destination.” It also showed the generic invalid name or path message for that Move. The original ID `DE56EB7A56EB5237:0000000000000000001D000000014A4B`, bytes and single-entry inventory were preserved.

Both sandbox audits passed. The live weak-identity SMB disconnect and Full qualification remain open.

## Source-bound artifacts

The timing traces and native results are retained under the marked `D:\RedSalamander.Perf\evidence\completed-runs\<run-id>\artifacts` directory.

| Timing run | Native results SHA-256 | Native trace SHA-256 |
| --- | --- | --- |
| `20261228T194156Z-44600-05212bb880f740108c89942dff141283` | `f2be81d950010eec32b4799835ba7fd85c24875b636a3db6fa7cf70d1ca4f1b9` | `a43fd52a0cfd55f8a5a46868933bd3968968bb11d84b8c2c10a579e8c9f72d85` |
| `20261228T194224Z-64796-96de64f136f4452fbb51520f578af61a` | `874dc745545646008fca82979d490319221c5cdad4604620dbfd5e136296afc8` | `209323eedf6bf602830401a97d976f2c413ebcc4f37c81be8755ddd3720b2de2` |
| `20261228T194252Z-52244-c5de131f57834ceca5e7f2051d84d579` | `0ede33470acd6dbf68d40deef5c9c5621962ab94065f8563f4f7eae2da4512b2` | `0ca65db2ab8414a0a46c8f4c8118077b3186961d17564e557312cf36dc9c0172` |
| `20261228T194314Z-86880-7cc5c463588a41f0982aa9c9b7225305` | `e50c396d8915c85768724c73d7f0cf4673604e08371f8b5623092dfbf95f9fae` | `41b9d42b7ccd394e271a1302fe6ca487919e509b174e65ad54585f8d89fae85a` |
| `20261228T194339Z-73472-9768f0d6ca6f4d0490ac38fb38016aa8` | `22bc0dfe98f1650131c6b27deb30c0032a3e99e93fa0c7e400e756376133a440` | `54d32077e61da6c863f49f4e5aa22a9defa4e13752d3726c7420693cb25211a0` |

The desktop proof is under `i71-desktop` in the D: run `20261228T194454Z-72848-b0cdd714522c4bb6a9c086637368103b`. The paired destination archive is C: run `20261228T194454Z-72848-898db0ae228c455c9a99de2eb8652795`.

| Desktop artifact | SHA-256 |
| --- | --- |
| `CrossExport-results.json` | `11f98a2f098926ab36625f5ccb2b75f891a7af6f263de2659271daac8a891fdd` |
| `sandbox-audit-d.json` | `60bf803a11ab1e5d4c540695fe03c0e9f0de8eabb59ceb5acf28aee2dea7945c` |
| `sandbox-audit-c.json` | `7283d1fabcffb6b02734e8d895f1ed0dd58b7badf5b547fec5328be2185a461d` |
| `independent-exports-observed.json` | `e9bd17aa554d02be0be96c762cd6ef79155a31959f358a3e9b9925b05553f45a` |
| `same-object-alias-observed.json` | `4a74ee492e459f054b3c9278491ddc622067b768e5887a501b9e84363daf0b25` |
