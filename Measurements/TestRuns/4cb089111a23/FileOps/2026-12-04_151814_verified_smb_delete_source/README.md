# Verified C: to SMB Delete source

The test-enabled x64 Release solution build completed with zero warnings and errors
at `ce0a7617faa64c9faf83b444e59927ee3596d8cb`. Build source snapshot
`ed364046affce8614a34cb4e14995e77ab2b7bbd1302305c598a885786f800d0` and receipt
`d3abc7deab84fdd2852a6bcbc6a5ba07d08ece3b8a80a90d9a73955d2652d341` bind the
execution to that build. The runner verified the receipt and used `--selftest-no-activate`.

Runner `20261204T151735Z-71460-c63789b683334b439f426f7bfcec718a` used the marked
C: sandbox and the registered signed SMB 3 test export. The operator confirmed that the
export uses the NAS's own storage. `REDSALAMANDER_SELFTEST_VERIFIED_SMB_ROOT` selected
that exact registered test directory. Setup, `FileOps_SmbMixedMove`, and cleanup passed.
Totals were 3 passed, 0 failed and 0 skipped. Repository qualification was `NOT_EVALUATED`.
The runner reported a pre-existing sandbox disk audit. The older entries were preserved.

| Collision control | Elapsed µs | Questions | Confirmed source removals | Observed result |
| --- | ---: | ---: | ---: | --- |
| Unregistered NAS | 151531 | 1 | 0 | Delete source withheld. Both files survived. |
| Stale NAS directory index | 150942 | 1 | 0 | Delete source withheld. Both files survived. |
| NAS occupant replaced during the question | 320116 | 1 | 0 | The replacement used the same size and last-write time. Completion was `S_FALSE` with the source retained. |
| Same-file C: and loopback SMB alias | 112894 | 1 | 0 | Delete source withheld with the alias deliberately registered. Both paths still read the source bytes. |
| Verified C: to NAS | 211253 | 1 | 1 | Delete source offered. The source was recycled and the NAS file kept its bytes. |

Every collision control reported `NotPublished` and zero bridge stages. The verified control
reported `Removed` and purged exactly one recycled fixture. The two ordinary mixed Move controls
still used one Managed stage each and confirmed both source removals. Their fixture times were
109789 µs and 309968 µs, with no verified-destination probes during those tasks. The same-share
source-only removal with separate permanent consent also passed. The run retired its owned SMB
fixture directory.

`FileOps.Conflict.VerifiedSmbDestination` recorded one refused proof of 2958 µs and four usable
pins of 6712, 41797, 4134 and 7772 µs in order. The replaced occupant had a usable runtime pin
with a different file index and the source was kept. These durations describe the observed run.

The raw runner files remain in the marked sandbox archive. SHA-256 digests

- `fileops/results.json` `524f74b8413c306024aad98605de90f801533e8e39d9b36c46f79ae633e7baf6`
- `fileops/trace.txt` `eb9335e2d23346412e74dd51f9a48db12c0152dd3edb0f01dcb101dcfe28dc92`
- `perf/perf_metrics.jsonl` `3faab8ac050ceedf0879b6f9d9f00b534fbdfb805332ba63f6b8a9c9dd880ad0`

The initial focused build preserved as runner `20261204T145704Z-28856-a2efa8f2ed804b1e985bfcf1608baa6c`
stopped at the zero-warning gate before executing the fixture. The accepted build declares the
SMB handle guard move-only.


## Settings and pre-push

The standalone settings suite in runner
`20261204T151913Z-40292-ffb94d6b78664948a3f4d6f87367aa99`
verified the empty default, round-tripped the UNC directory and full unsigned pins,
and rejected zero and malformed pins. Its output SHA-256 is
`36d35fd0352cf04fcb654edf87c25530ca40918d5069a9c026da77361a565d47`.

Thirteen pre-push entries passed. The compiler-free PowerShell suite reported 1546
passes and two source-contract failures. The follow-up places the sandbox refusal
directly after the loopback probe and restores the new field to the Commands
persistence table. Four desktop entries remained pending. The failed run and both
assertions remain in the runner archive.
