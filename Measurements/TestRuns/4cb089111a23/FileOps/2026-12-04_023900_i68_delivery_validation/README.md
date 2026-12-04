# I68 delivery validation

The [local native profile checks](../2026-12-04_021000_i68_native_profiles/README.md)
record the test-enabled x64 Debug, x64 ASan Debug and ARM64 Release builds.
The [integrated x64 Release checks](../2026-12-04_011700_i68_d3_native_move/README.md)
record the collision matrix, live SMB tests and noncolliding Move probe counts.

## Local PrePush failure and fixture correction

The first x64 Release PrePush run compared D-3 candidate
`d199b106029c29f9abba14ea742f9bd54aae366f` against the pre-D-1 main
`34dad42488dc80f6e8b4a642810bb2a0b9a10dbd`. The build had zero warnings and
errors and published receipt
`b5555c238220053f866f3baac309a8c109becc0409d7cb3f597a274febecb915`.
Run `20261204T002349Z-60984-34b3386d78e04d5cb2a78c29beba55cc` reported
1,846 passed, 1 failed and 32 skipped. Commands, File Operations and two
interactive viewer entries were pending under the local desktop agreement policy.
The preserved results JSON and dashboard SHA-256 values are
`aa1771ed3fd86a9c31db9bdee5b1bb425db25b2d835320146ac12504e6f4b54c` and
`93c20e1814b544aebbe813f894c3ece7754a25e873589f9c44f97698e9936eb5`.

The failing packaging fixture exercised the unmocked contained streaming launch
of a synthetic executable and reported `CreateProcessW failed`. The relevant
fixture and packaging source were identical in the pre-I68 baseline. The focused
replay `20261204T013011Z-65664-d8514dddb92a4bb98ab953470503e919` identified
the call to `Assert-RSPortableLauncherHelp`. The corrected group passed all 11
checks in `20261204T013152Z-58576-e3060115c7cc4d5d8926a114ebac472b`.
[PR #502](https://github.com/RedSalamanders/RedSalamander/pull/502) verifies both
launcher names and switches, and the working directory outside the extraction.

## Corrected local PrePush

Run `20261204T015508Z-11728-c133c23b898c41bd8b2728d057d2bf60` used x64 Release
at `96070c4c5bc7048d5725ecc744722ba88e83916e`. Its comparison base was
`f81e5af6f093f90ec45360ca4980880ec763a306`, the approved changelog fold, and
Fresh PrePush executed all 14 noninteractive entries. Snapshot
`e59e4e56e661dc2a548f04cad37d9a4be14fd67833d325e856bf1ecf2ddc7d28` and
final re-attested receipt
`dcddb24205402b2ae0fe8a189aae83c3a1712f0ac6481d33f5903230612ec249` bind the run.
Both Release builds finished with zero warnings and errors.

The change verdict was `PASSED` with 1,847 passed, 0 failed and 32 skipped.
All 1,547 tooling cases and 35 build-toolchain cases passed. The 32 Compare
Directories skips retain their reasons in the original result. The repository
verdict was `NOT_EVALUATED` with exit 2 and four local desktop entries pending.
The v2 and v1 results SHA-256 values are
`8d6c40015f5c43194690e1f8b6ca5228235d680b3e2d80b33ce6170e50d6fc44` and
`d442cd5595d53263568d13d1a3acb6c2103def3761b8a292e1bae5ec76ae3354`.
