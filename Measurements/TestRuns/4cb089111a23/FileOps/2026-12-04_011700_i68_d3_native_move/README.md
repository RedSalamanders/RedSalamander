# I68 D-3 Native Move source-only removal

The test-enabled x64 Release build at `cbdb698d9120910683e233f1c7006b243ca1f18a`
had zero warnings and errors. Its source snapshot was
`fe8ec3ea302e473de34abe196fd0751cf212ab50a25022fa657a9605b74ce61c` and its receipt was
`6bfc37405559510525a4cc657ab4940836d56553f6557bf8e459353812e16a3c`. The four follow-up cases verified that same receipt.
All five cases used the no-activation route. Repository qualification was `NOT_EVALUATED`.

| Case | Archived runner ID | Passed / failed / skipped | Native results SHA-256 |
|---|---|---|---|
| Native Move review and physical volumes | `20261204T000617Z-32576-ab6da18070524035ab5edb65e7022c03` | 3 / 0 / 0 | `4f6b1523a93fcdfe1c2735a73a22fb0f8bbba763d926b3b169a5de9295bb4edc` |
| Live SMB mixed Move and Native collision | `20261204T001741Z-69536-43500a63a61d4cdeacf0d8d7098a0419` | 3 / 0 / 0 | `be0888d57c4ac005f31fe5dda2c7b5b496958dc892c6da092a3fe00330c570a0` |
| Repeat-decision contracts | `20261204T001932Z-69536-77f70c8017ab4079b2e3236bce8efd3f` | 3 / 0 / 0 | `6a38d69008accc5aa938e55cf093d19f17651c77d10f35b2c378fa9c8daa6e86` |
| Provider capability matrix | `20261204T002030Z-69536-bc87fe101be24540a812625182b19e17` | 3 / 0 / 0 | `d127cf5dd74420aca0847430029c0ffc41dcaefdca07cb05bcbf10360fb1f4c7` |
| Corroborated NAS Delete after integration | `20261204T002212Z-69536-db6624e447f74270bc1a8761fee01e34` | 3 / 0 / 0 | `bd8ab2522656b9e376f82a4e1c772548d419ad0624cc3d90b63b236c4ab5f02f` |

| Native shape | Observed File Operations result |
|---|---|
| Selected file and destination arriving after preflight | Confirmed source removal with the prior destination bytes and no publication |
| Sixteen colliding files with an active same-size-and-date rule | One question, sixteen confirmed source removals, empty source root removed, no destination publication |
| Discard and Skip in one merge | Known partial work, retained source root, preserved destination and no rename publication |
| Discard and rename in one merge | Confirmed publication and source-root removal, with the original collision destination preserved |
| Source rewritten in place with unchanged ID, displayed date and size | New provider revision detected. The source survived with a typed Skip and `S_FALSE` |
| Changed merge child alongside a valid rename | Changed child and source root retained with `S_FALSE`. Sibling publication remained definite |
| Replaced or missing destination with Apply to all armed | Original source survived and the selected item reported Skip with `S_FALSE` |
| Confirmed rename plus indeterminate source-only removal | Known publication, indeterminate completion and one removal attempt |

The sixteen-collision fixture took 447.152 ms through receipt checks and Recycle purge.
The live SMB collision used the same-share distinctness check, followed by one corroborated
permanent removal after explicit consent. Its controlled unavailable-Recycle signal came
from the fixture. The file bindings returned Unsupported, and the actual SMB provider
consumed the accepted facts on its deleting handle. The two-file collision facts sample
for this scenario took 483.396 ms.

The two noncolliding mixtures used the same fixture as the
[D-1 SMB run](../2026-12-03_233900_i68_d1_distinctness/README.md).
Both directions used one bridge stage and produced no source-removal collision probes.

| Noncolliding route | Baseline identity binds | Candidate identity binds | Baseline wall time | Candidate wall time |
|---|---:|---:|---:|---:|
| Local Native plus corroborated SMB Managed | 61 | 61 | 87.425 ms | 587.714 ms |
| SMB Native plus Local Managed | 25 | 25 | 301.898 ms | 2,098.370 ms |

The bind counts come from the instrumented task windows, on the same machine and SMB
fixture. The wall samples were taken under different loads and describe those runs only.

The physical-volume pair and alias refusals passed again. The provider matrix kept
unproved mixed, unqualified remote and non-Local destructive routes withheld. The
repeat test checked the contextual rule placement and scope, and the live NAS case
verified that D-5 still guards membership and type.

Earlier evidence remains available. The first changed-source test did not perform a write
because its writer required a new name. The next run retained the changed source but
reported E_UNEXPECTED, which the original assertion missed. A third run stopped its
controlled revision mutation because the staged writer replaced the object ID. The
final test uses a direct fixture write, compares ID, displayed size and date and revision,
and asserts task status and typed item completion together. The old race-injector source
check and I64's renamed heading link were also corrected.

| Earlier attempt | Archived runner ID |
|---|---|
| Changed-source fixture used exclusive creation | `20261203T231650Z-65296-5ae0e3785f784c6cb0393ff8e2a920ea` |
| File outcomes passed while the trace reported E_UNEXPECTED for retention | `20261203T233405Z-76376-826cd70fc9074283beed1194c3c7bc19` |
| Staged fixture overwrite changed the object ID | `20261203T235420Z-67044-2f39402912b448228592228b64db4540` |

Performance JSONL SHA-256 hashes

- Native Move review and physical volumes: `f04351d22fe6ee9ba915cfd3cc5ce65e2b62fb0998989514c69200fe0d363617`
- Live SMB mixed Move and Native collision: `9e4382004b6144664b5fe92fce56ea580abfa4b359fa98f404336d3f0457392e`
- Repeat-decision contracts: `c941866cb75b348560fdbdf09b4a0852b8bc92130d8654104df9fdd8f8c13a49`
- Provider capability matrix: `ffbb255cd79cfb55a5ff8a8d44fa5603054f3eb297b1d25faf52910e3b2e779e`
- Corroborated NAS Delete after integration: `b0334a80cbbf5499697455fb02aac2267c63c39504c5a91d80cf1c672b110927`
