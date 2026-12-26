# I71 merged-main SMB Move replay

Source `5b06f5607e08539357b4d05c09f86b1b56e2b142` includes [PR #570](https://github.com/RedSalamanders/RedSalamander/pull/570). A fresh test-enabled x64 Release rebuild completed with zero warnings and errors. The runner verified receipt `970e2ceb6a73a09908c268d327bacb0d128c0a4e2396c7f62f70d0301b559bf3` for source snapshot `3f581eb1b42fc890aea8b227e49c7f99c46144875d0bc907ae1873781fc7fdd1`. The receipt file's SHA-256 is `5162E5A3C0A8308EC67BDD67155EC26F3F8469FC0CC935BE437A4129AE7E9516`.

## Focused SMB case

```powershell
pwsh -NoLogo -NoProfile -File ./Tools/Run-AllTests.ps1 -Suite FileOps -CaseFilter FileOps_SelectionShapeSmb -NonInteractive -SkipBuild -Platform x64 -Configuration Release -TestRoot 'D:/RedSalamander.Perf'
```

Run `20261226T145451Z-53832-35d2b1e50a8a49c89c3665fba1631170` used the registered direct SMB fixture and Local NTFS sources. The native case, setup and cleanup passed with zero failures, skips or disk audit issues. The runner recorded the focused repository verdict `NOT EVALUATED` and exit code 2.

| Check | Result |
| --- | --- |
| Parallel Move Retry removal | The fixture injected one known source-removal refusal after publishing the four files. The final-name probe matched the held file before the question and again after the single Retry answer. Competing write and delete opens received sharing violations. Retry removed the original, preserved destination bytes, and left no stage. The task created four writers for four files. |
| Nested parallel Move | All 13 files and six directories arrived, including the zero-byte file and both empty directories. The run matched directory last-write times, delivered 79,872 bytes, enumerated six source directories once each, and reached four active transfers. The source tree was removed and no stage remained. |

All six transfer shapes met their byte and concurrency assertions. The new-child, Cancel, Keep original and uncertain-outcome controls also passed.

The governed run archive retained `fileops/results.json` (SHA-256 `621B1767B17F508EC22FE19234929EBD6406D7592B8D157DFF2FF28CD6D00ACE`), `fileops/trace.txt` (SHA-256 `5F98E2F33240B7CF9E8FF6766F1B088ADFA685AFEABFB075E79DF1C8FBACA0AE`), and `perf/perf_metrics.jsonl` (SHA-256 `69D94781CB09D272FF73DCABAEC295AB565909706E1E52DE42CD6A368E46B204`).

The wider Tier 1 checks, provider coverage and Full qualification remain open.
