# I68 D-5 corroborated SMB Delete

The test-enabled x64 Release baseline used the existing corroborated provider, with source
snapshot `43ace919d55124d5d66a45e357ad74c9864425d61b876d23280af27dc9418aef`
and receipt `14f3a1782eb400dedab2636f2689a2f6a7c04aa73e3a0af85ffd7195424f6367`.
The candidate built at `f8d185c92d70634cf5c51092bacf5cd1a2b75b74` with zero warnings and errors.
Its source snapshot was `c8ad0322c47a12a62875c3c8bded86c419910d952572d11b4cde49dd1b0cb370`
and its receipt was `78abacbd6e5e269a2ce856e85e9234f129eb667e86c905e2f1ce344a94c00e81`.
The candidate's three follow-up cases verified that same receipt. All runs used the
no-activation path. Repository qualification was `NOT_EVALUATED`. The runner planning
contracts passed 66 checks.

| Case | Archived runner ID | Passed / failed / skipped | Native results SHA-256 |
|---|---|---|---|
| Live NAS, before | `20261203T231250Z-11412-967e918448cc4de69b7cc335b88a46b6` | 3 / 0 / 0 | `43a8351df2a55d7b8722b1209d4ca72429ef53df0c3be450b930c0b81d885708` |
| Live NAS, candidate | `20261203T233219Z-72200-87feae016d304c6a90babb0a28c3873c` | 3 / 0 / 0 | `ca393d2baec0bae280a0a89ccbadf307f69d48171d4d7a1a168782e438273c76` |
| Pinned-tree change and kind checks | `20261203T234814Z-67636-763a0077ee2f4197bf1abfcb3e09f613` | 3 / 0 / 0 | `8ff62479433197206cd00ba2c7584898054590206741c323c779bec57eb70015` |
| Pinned-tree archive writer interlock | `20261203T234909Z-67636-acc407d4f219472bbb4e5231fff3a866` | 3 / 0 / 0 | `75820d6209e325fc7d404e05ccef2095c375678dc516797ac331a9dedacf9d97` |
| SMB guarded Recycle refusal | `20261203T235003Z-67636-40479fb8de3b4af3b7af57139535afce` | 3 / 0 / 0 | `721f412561176f3c5a7a36ded9b6e5f1421f8814478c28921a3fdb94ed583503` |

The registered SMB source returned `Unsupported` for `FileIdInfo`. Both runs successfully
deleted a regular file and a folder with three descendants after explicit Delete by name
consent. The stable tree had four three-entry manifest listings in each run. The regular
file had no manifest walk. The candidate recorded one matched provider facts sample on
each no-follow deleting handle, at 3.784 ms for the file and 1.256 ms for the tree root.
It reuses the sample for type and progress. Those durations include the provider wrapper.

| Positive fixture | Baseline admission to card | Candidate admission to card | Baseline answer to terminal | Candidate answer to terminal |
|---|---:|---:|---:|---:|
| Regular file | 56.099 ms | 64.611 ms | 53.378 ms | 51.611 ms |
| Three descendants and selected root | 244.208 ms | 36.841 ms | 796.920 ms | 190.757 ms |

These are single observations. They verify the path and sample counts. The end-to-end
timings include SMB and host work and cannot attribute the elapsed differences to a
single metadata read.

| Live control | Differing corroboration fields, both runs | Observed outcome |
|---|---|---|
| Metadata-only drift | Last-write | Original survived |
| Same-kind path reuse | Last-write, creation, file index | Replacement survived |
| New descendant | Last-write, manifest, membership | Root and both descendants survived |
| File replaced by folder | Kind, attributes, size, last-write, creation, file index, manifest, membership | Folder and child survived |

All four live refusals reported `0x8007051A` at
`delete.confirmation.identityChanged`. The original NAS report lacks a field trace.
The local pinned-tree fixture independently changed a selected folder to a junction and
received `0x8007051A`, keeping the junction and its target. It also replaced a listed file
with a folder after the provider's listing. The provider refused the mutation with the
original path still present, and the fixture canceled after observing that refusal.
The archive-writer and ordinary SMB Recycle cases preserved their existing interlocks,
consent and receipts.

The initial restore-blocked attempt remains recorded at
`20261203T230958Z-52164-7802b89d80ed4ed1b10059ef2aeb471e`. The test-enabled build
resumed after restoring the checked-in dependency pins.

Performance JSONL SHA-256 hashes

- Live NAS, before: `d5f70c813c53d605aef5a599fa39e34e8d9d3add3e1d92aa7daed8bbb48abdb0`
- Live NAS, candidate: `c99cbdc7ca9b2748ffee8a106200c54054942a3e3fe4a7944deb071647cfe84b`
- Pinned-tree change and kind checks: `74fabe99744ab9aa8b0afee896ce0d2b888a064b4e58a5ee1c774afd33095788`
- Pinned-tree archive writer interlock: `9641df2086e7978248431db7557602a1fbe3cfa8899e1211b364f79e634d91b9`
- SMB guarded Recycle refusal: `495b6c875ea58e4531b7d2fb7d49aa68e90b76c9c7500d75851ff14e679c5074`
