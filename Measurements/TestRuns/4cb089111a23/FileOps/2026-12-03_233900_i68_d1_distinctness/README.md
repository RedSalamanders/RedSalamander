# I68 D-1 destructive distinctness

The x64 Release test-enabled candidate was built on main `34dad42488dc80f6e8b4a642810bb2a0b9a10dbd`
with zero warnings and errors. The source snapshot was
`7c35428dff2a0db4412752bc2c6ddfdf2006e0193c05af9e586d01323f3b3cd0` and the build receipt was
`87b855f3984d08b2bc512541f63ed0136b4a8e039f5b7b53a484c7e1e9d10ea2`. The executable SHA-256 was
`d52055bd6f355ffc665044a78ec28fd25ce26fe746d18f85a115b6b82edd9200` and the Local provider SHA-256
was `3aa260363bf11315801dcaa8de94dada078699c872011416e4648e416726a797`.

These are focused no-activation runs. The runner recorded repository qualification as `NOT_EVALUATED`.

| Case and treatment | Archived runner ID | Passed / failed / skipped | Native results SHA-256 |
|---|---|---|---|
| Review remediation, main baseline | `20261203T220950Z-42640-482a5bf7ca3d4da99b4dc2e7a1ef3eef` | 3 / 0 / 0 | `ff37dbbf2ca7b333aa5ea22fd2601b860cee8435d3f9459e2345e7d9b9f47c0f` |
| Review remediation, candidate on two marked native volumes | `20261203T222937Z-76720-da53fce6c1cd41cab4f58ec59077ed19` | 3 / 0 / 0 | `93d3089d7089a255d12b5e82ef30616c05208acc1894a7d14380d48af5b1237e` |
| SMB mixed Move and distinctness, verified candidate receipt | `20261203T223822Z-32420-a2c466a9414d4864b38192bcb9cd79da` | 3 / 0 / 0 | `8747a77ed8c4cd4d6f84bbdc9a709a00e49a821a5acf784a30021b5c3daec36b` |

| Local control | Baseline wall time | Candidate wall time | Observed outcome |
|---|---:|---:|---|
| Cross-view alias of one entry | 30.945 ms | 30.135 ms | Same original bytes and source action withheld |
| Distinct names on one native volume | 29.725 ms | 29.623 ms | Other actions available and source action withheld |
| Cross-view identityless replacement | 30.046 ms | 30.294 ms | Completed publication and retained source |
| Two disjoint native volume devices | — | 100.105 ms | Managed Move offered one prompt, recycled its source, preserved the destination and recorded removal without publication |

The positive two-volume witness includes admission, verification and fixture cleanup. Its two
native-volume probes took 28 µs and 37 µs and each recognized two opened native-device names.
The same-volume probes took 30–50 µs and refused distinctness. These are individual correctness
observations without a wall-time budget.

The registered SMB share used the controlled sharing proof with both files on the same share.
The positive probe took 89.997 ms including retries. The injected unenforced-sharing control
refused at 0.133 ms. Mixed Local/SMB pairs in both directions and the synthetic unqualified
SMB view were withheld. The provider-policy control withheld the non-Local pair. Both ordinary
mixed Native/Managed moves preserved their expected bytes and retired their fixture. No second
physical SMB export was registered for positive cross-export qualification.

The candidate performance JSONL SHA-256 was
`3e97e116eb48f8cb5b7b1b4776cc9997de165e85d1fc0dc3addae253ba51815d` for review remediation and
`fb6b45d0cacea54e6f57f703dc9a0a238c25eda9899595f538d61a553cb1d6ed` for SMB mixed Move.
