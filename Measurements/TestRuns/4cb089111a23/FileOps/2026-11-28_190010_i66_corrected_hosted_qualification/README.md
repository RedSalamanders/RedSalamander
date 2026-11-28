# I66 corrected hosted x64 and ARM64 qualification

[Run 46161608596](https://github.com/RedSalamanders/RedSalamander/actions/runs/46161608596) admitted
`5a4ea33791a35a6d27c47413af6295ae53e8e407` with Release version `7.0.1134`. Both test-enabled
Release builds passed. The native x64 step passed and the native ARM64 step failed. The combined
test gate and production jobs were skipped.

## x64

The source-bound ReleaseTest receipt records 3,051 required cases executed, zero failures, 72
expected skips, zero unexpected skips, and a passing Release assertion probe. The original
Commands report was 965 passed, zero failed and five skipped. The repaired throughput restart
passed in 11,066 ms. The original File Operations report was 293 passed, zero failed and 37
skipped. The repaired dense Rename witness in `FileOps_SafetyRemediationContracts` passed in
35,500 ms. [Hosted x64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46161608596/job/141055362474)

## ARM64

The original Commands report was 963 passed, one failed and six skipped. The repaired restart,
throughput disclosure, Compare Directories options and conflict inspection all passed. The
localized-dialog case reported a foreground ownership change before execution, with a foreign
console at PID 7748. Preferences PageDown skipped after a separate foreground change.

The isolated localized-dialog replay passed in 49 ms and exited zero. The contained process drained
before desktop retirement refused a second console, PID 1996. The later hosted-agent foreground
observation had PID 2820. The evidence leaves console creation unproved. The retirement failure
left subsequent desktop coverage pending. [Hosted ARM64 job](https://github.com/RedSalamanders/RedSalamander/actions/runs/46161608596/job/141055362512)

## Archived evidence

| Hosted artifact | Marked-sandbox archive | SHA-256 |
| --- | --- | --- |
| x64 job log | `20261128T193304Z-75056-2b1e980d103f4f22a4862873ee086429` | `FE0144E6E3C7450086ADEA4975D099B0F1D8A94164FEBF3CCD0E64E8E90B97E9` |
| x64 native ZIP 15277602506 | `20261128T193303Z-17116-67ac7e9f0b9f402388eae549f3fa354a` | `31B08647B95D78702AE31E6C8EB40037BF9EFB47035614F65F432E94C76E8024` |
| x64 ReleaseTest receipt ZIP 15277344146 | `20261128T193054Z-42188-b2e44334b454478298d470b0616f4451` | `7D7277C63624129222C850F9396E381BA92670DAC669E982FB23C6EEBF3D1267` |
| ARM64 job log | `20261128T192448Z-41000-07560c6360c74b0da3abe6f191590822` | `709CE4FDAA4B76AD8FE3BE24F28D778A61574E3D420BC37AC5889A3A67AB7FB7` |
| ARM64 native ZIP 15277936901 | `20261128T192447Z-15392-6d9dd22cfd3b45a78d38439823ebfe1e` | `D89EBFC082C75D019A47E2088206E144B21A6E56DB04FCF588DCCE3A4B5AE939` |

Raw x64 Commands and File Operations reports are in native run
`20261128T180022Z-6812-5a948260225c4ee7aaa6d4683836fbbb`. ARM64's original and isolated reports
are under `artifacts/selftest/previous_run/commands` and `artifacts/selftest/last_run/commands`
in native run `20261128T175621Z-8364-2bad3b0997fe440f9c023b52201cd4d8`.

[The later mixed Move qualification](https://github.com/RedSalamanders/RedSalamander/actions/runs/46171615800)
admitted `880ca46ee3e77d90bfffcdc74f4465ff6f8b12ae` and queued two architecture jobs. Its verdict
and the remaining live-provider gates are open.
