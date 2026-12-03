# I68 D-2 contextual collision rules

The test-enabled x64 Release build at `191358dcffb1bd27c263b4456423d7ba25e6c2d6`
had zero warnings and errors. Its source snapshot was
`d620b1a8cf330cbf44784ead6f26c745eff7235ca8421d4baff5ae11828691e0` and its receipt was
`41cee1b177fd8bd03d4ae907804db49d9e8fd5cf2a1c6c9005468681a26f7fa5`. Both exact cases ran without
activation. The runner recorded repository qualification as `NOT_EVALUATED`.

| Case | Archived runner ID | Passed / failed / skipped | Native results SHA-256 |
|---|---|---|---|
| Repeat-decision contracts | `20261203T233405Z-54136-c115277074e546b1bc1f152950076526` | 3 / 0 / 0 | `c6f3832d2cbea4f3849fc385fe1dfaafcf12c06b03b527760abe66b4d606d421` |
| Review remediation and contextual execution | `20261203T234448Z-62808-6d85c5bb7f52481eb17c98ff1e2effa2` | 3 / 0 / 0 | `7921fd7a889b0fd236b49ebd2a689c3f4e9c7936cfbb4db0200460e02b162235` |

The action matrix covered 28 buckets, 64 permission combinations, default and Escape, and
the placement of zero, one and several extra actions. It rejected stale scopes, replaced
opposing same-facts grants, preserved direct repeat consent, and checked that a synthetic
policy disagreement produces a new question. The five 16-pass batches took 469–613 µs
each on this machine with a stable workload checksum of 3,332,096. There is no paired
performance baseline for this matrix.

In the bridge execution fixture, agreeing replacement rules produced four publications
and one Skip. The older and smaller rules each received two Issues credits, with every pair
credited once. The skip-same, replace-older and combined-grant cases verified retained files,
replacements and the terminal counts. An eligible bin-less source pair used one collision
answer, one endpoint consent and two confirmed source removals, with no destination
publication. The live two-volume distinctness case passed again.

The localization contracts passed 12 tests, the spec information architecture passed 88,
and the source contracts passed 249. The source contracts now require both qualified D-1
endpoint tuples and the bridge cleanup permission. The Czech, French, Japanese and
Slovak strings await human translation review.

The failed runs remain archived. The first build raised two compiler warnings. Later
attempts exposed missing fixture task IDs, a single-item Recycle seam used on two names,
and a matrix expectation that still put Delete source under More. The final focused
runs include those fixture and assertion corrections.

| Earlier attempt | Archived runner ID |
|---|---|
| Warning-only build rejection | `20261203T224805Z-52576-8830c7d74c1547ac9b380bc97836b34c` |
| Issues fixture used zero task IDs | `20261203T225510Z-32268-004ce3610e5048c7aba1954a72b478f3` |
| Recycle test seam used the wrong argument form | `20261203T230505Z-29460-6c8287520ec8412d98fc6710f284c461` |
| Old direct-action placement assertion | `20261203T232603Z-58116-92e402f6e2cf4b92927ab90bb6810be5` |

Performance JSONL SHA-256 hashes

- Repeat-decision contracts: `56c8c47a0157284416ab914d52ab05bdcd636c0f2202ddf10902afd767c5aaf4`
- Review remediation and contextual execution: `cab622b4e35f25bcf7e245e4ad5aa56ff413f63088d0c0d11ea6f6fef3557408`
