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
