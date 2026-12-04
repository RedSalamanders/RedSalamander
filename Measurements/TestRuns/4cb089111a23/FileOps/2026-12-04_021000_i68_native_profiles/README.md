# I68 local native profile checks

All three test-enabled builds finished with zero warnings and errors. The local host
executed x64. The ARM64 row is cross-build evidence. The
[D-3 x64 Release archive](../2026-12-04_011700_i68_d3_native_move/README.md)
contains the same product code and the integrated Release cases.

| Profile | Git commit | Source snapshot | Build receipt |
|---|---|---|---|
| x64 Debug | `cbdb698d9120910683e233f1c7006b243ca1f18a` | `169f2ca568cdd9055d3f6743b5b48d0ec6e94cfb3c68fc55fac323fc09336112` | `507c44accdf7d013848f90cac7a5bf246650f0ead8bc5832d46595d5316bf6fc` |
| x64 ASan Debug | `490137c23175ea7d2bfd8891902e4b1a1f2d8352` | `d4820851e6339c10b202705040dc3b693cc4c26fdd2f365453e7282ecd20c22e` | `44bb02b3b89e60669650042f58f2639a0a5cc17549d32ce58d3078e7eaf5879e` |
| ARM64 Release | `cbdb698d9120910683e233f1c7006b243ca1f18a` | `169f2ca568cdd9055d3f6743b5b48d0ec6e94cfb3c68fc55fac323fc09336112` | `83ce814295ffa9142358a1b43c4391984480e2771cd1563485e0161a1427ef87` |

| Profile | Exact File Operations case | Archived runner ID | Passed / failed / skipped | Native results SHA-256 |
|---|---|---|---|---|
| x64 Debug | Review remediation | `20261204T002206Z-25064-d2f11993df80465dbd639ed2ae6c1496` | 3 / 0 / 0 | `dccd0a168513ab5e09ec23c9888bee0a7ef03314149a411bd1dd7e209ec9161c` |
| x64 ASan Debug | Review remediation | `20261204T005718Z-37580-0e3d1e93dacd451c883dfd2d05fed3f8` | 3 / 0 / 0 | `e60f35147421822efe596dffeeb3f26ed82b7f2eb961361bce44cdb2ca6c757d` |
| x64 ASan Debug | Repeat decisions | `20261204T010650Z-32684-4b0a7dfa68674aaeaaf607f20569b366` | 3 / 0 / 0 | `d5508c57b30a72401d2e560edb5bb6b323d330e252a32a5cb134312f1780406a` |
| x64 ASan Debug | Live NAS Delete by name | `20261204T010750Z-32684-ea75f1ebf0c24556a306611afec0460b` | 3 / 0 / 0 | `5f3c30a80431d8d7d02b23e11d3b673f35a72512b66bace46023b1c1180d5086` |
| x64 ASan Debug | Live SMB mixed Move | `20261204T010844Z-32684-69692fcf877e46b2aced75bc7fb2dda4` | 3 / 0 / 0 | `3d53861ab1fda7b843947ed9ff9e7a5fbb1db225311670948e9e9336c6587feb` |

The x64 Debug and ASan Review cases exercised the native Move receipt matrix and
both marked volumes. The ASan repeat test verified policy scope and placement.
The live NAS and SMB cases verified provider operations with the same ASan
receipt. All are focused no-activation runs with repository status
`NOT_EVALUATED`. The results are separate from full native or desktop acceptance.

## ASan restore and receipt recovery

The first pinned ASan restore failed in OpenSSL's Debug link with `LNK1158`.
The generated Debug linker flags requested incremental linking. The failed
nmake output had SHA-256
`7b76ae250c2e50d6dcffcd07a84940f467837eae85351c0954681abf1e840c7d`.
The source-bound chainload now gives ASan dependencies full Debug links and
keeps debug symbols. OpenSSL's generated CMake cache reported `/INCREMENTAL:NO`
for executables, modules and shared libraries. The pinned restore and OpenSSL's
post-build validation completed. [Microsoft ASan guidance](https://learn.microsoft.com/en-us/cpp/sanitizers/asan-known-issues?view=msvc-170)

The first test launch rejected the earlier successful direct project build's
receipt because it did not cover the runner's selected project union. The
canonical case rebuilt and attested its union. The remaining cases reused that
receipt with byte verification. The interrupted attempts remain available as
`20261204T005433Z-19408-df4c29ef6e3d432f89fe5994ecaf7fee`,
`20261204T005529Z-19408-374fd67f27ff491094d29c5545a70772`,
`20261204T005546Z-19408-2b75c7b3362e46afbe6c5151945d1da0` and
`20261204T005603Z-19408-993c48a652fd4df0af2fb6108b227c62`.
