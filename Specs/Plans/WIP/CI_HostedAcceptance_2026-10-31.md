# I56 Hosted acceptance of unified CI

Status: ACTIVE - implementation is delivered; hosted qualification, account capabilities and publication readiness remain explicit.
Priority: P1.
Owner: organization maintainer for account/visibility/secrets; project owners for native failures; CI maintainer for receipts, workflow integration and this checklist.
Prepared: 2026-10-31 from main 738745a8b986d6fdb021f20dd553f45064b71932 in ej/ci-artifact-closeout-20261031.
Scope: RedSalamander, DxUi, RedXe, RedMonitor, RedPrism and RedTilde.

## Authority and separation

The owner explicitly selected "Close implementation and track hosted acceptance separately" on 2026-10-31.
[I55](../Done/CI_OrganizationStandardization_2026-10-29.md) therefore records implementation closeout, not all-six qualification.
This is the single successor for the remaining hosted CI acceptance. [I50](CodeReview_MainMerges_2026-10-28.md) retains the outstanding product/runtime findings from the archived [I51](../Done/Terminal_Ghostty140_Integration_2026-10-28.md).

The same owner removed all hosted publication workflows from DxUi. Both SDK ZIPs remain internal qualification
artifacts, including the native extracted-consumer checks. DxUi has no Prepare, public-release, winget or gallery
publication action. The five applications retain explicit artifact-only publication.

Engine deployment is phased under the owner's public-project continuation: the four public projects target v1.0.7
source e32cf9f9b29f4e817decb09e1be44be7fc1a94de; the two private projects retain v1.0.6 source
19710a8aeac979a82e83bec82e8b866cee3d3deb unchanged. Each project's manifest and reusable callers must agree.
A receipt from an older engine identity never qualifies its changed deployment. Actual rollout and evidence are recorded below.

Normative owners: [hosted CI](../../Build/Build_UnifiedCI.md), [build identity](../../Build/Build_Toolchain.md),
[test evidence](../../Testing/Testing_RunEvidence.md), [self-tests](../../Testing/Testing_SelfTests.md),
[portable ZIPs](../../Installer/Installer_PortableZip.md), [winget](../../Installer/WingetIntegration.md),
and the [shared engine contract](https://github.com/RedSalamanders/.github/blob/main/Specs/CI.md).

## Checklist

- [ ] Resolve RedSalamander's actual regression and evidence-upload failures with the existing native/test owners; retain original failing cases and receipts.
- [x] Resolve RedXe's executable/catalogue source-role mismatch without changing pins or lowering dependency/native acceptance requirements. Original run 41207884174 passed both native regressions/probes, the global barrier, production and ZIP smoke; its public Prepare acceptance is recorded below.
- [ ] Owner resolves the RedPrism/RedTilde billing/visibility prerequisites; confirm real compiler-free CI, CodeQL and dependency review execute.
- [ ] Apply and verify the common required checks, organization-owner PR-only emergency route, supported dependency/security settings and absence of duplicate managed native CodeQL in those two repositories.
- [ ] Complete original successful main qualification against each approved deployed engine on native x64 and ARM64 for all six; verify actual regression counts, active failure probes, global barrier, production roles and ZIP/SDK smoke.
- [ ] Independently verify matching retained descriptors, receipts, SHA-256 ZIP bytes and actual job ordering. Admission-only green runs never satisfy this item.
- [ ] Execute artifact-only Prepare against each of the five applications' current successful source/engine qualifications; preserve refusal tests and keep all public writes skipped.
- [x] Verify repository credential metadata and execute the authorized promotion preflight: existing token authentication passed; organization-secret administration was refused before any secret changed.
- [x] Owner creates organization WINGET_TOKEN; verify the updated public-repositories-except-DxUi access policy and remove the two repository overrides after explicit authorization. Private application access remains part of their pending public transition.
- [x] Execute the trusted-main read-only credential check against the effective organization token; retain authentication/scope evidence separately from actual publication/native-install readiness. Run 41200876308 passed.
- [ ] Re-run the central compiler-free dependency observer to readable six-of-six coverage and current immutable engine pins.
- [ ] Reconcile this checklist and move this acceptance record to Done only after its actual applicable evidence exists.

## Last observed hosted state before v1.0.6 integration

| Project | Source/run | Observed evidence and remaining work |
|---|---|---|
| RedSalamander | 738745a8b986d6fdb021f20dd553f45064b71932; [41147854938](https://github.com/RedSalamanders/RedSalamander/actions/runs/41147854938) | Both native builds reached regression. Regression steps failed; Git fixture long-path errors and an upload-artifact root-directory mismatch were observed. The global barrier and production were skipped. Diagnose complete failed-case evidence; these observations are not a claim that all failures share one cause. |
| RedXe | 98e6f8c94c1957f7822b28065ca27ec6d1b2d6ca; [41147447636](https://github.com/RedSalamanders/RedXe/actions/runs/41147447636) | Both test-role builds failed restoration: the pinned database has no curl 8.23.0 or yyjson 0.13.0 entry. Earlier successful 41136579577 does not qualify these later inputs. |
| DxUi | 39f3400893dd1fb71278fb075d402f2e3fb95627; [41147350129](https://github.com/RedSalamanders/DxUi/actions/runs/41147350129) | Both native regression/probe, global barrier, production SDK and extracted-consumer stages passed with v1.0.5. Repeat for the deployed v1.0.6 identity; no publication check applies. |
| RedMonitor | c1a46d1fab31e98ceb8386781f45e87ee1d5bfaf; [41147644322](https://github.com/RedSalamanders/RedMonitor/actions/runs/41147644322) | Both native regression/probe, barrier, production and ZIP smoke passed with v1.0.5. Current artifact-only Prepare 41196277999 passed and its downloaded bytes were independently verified. Repeat for v1.0.6. |
| RedPrism | main 045581b4ca636c7d1f2515c834eab214a38c2eea; PR 23 merged | Private. Main CI 41147305566 failed before any job step because of billing/spending limits. No hosted native qualification exists; the retained local x64 proof is narrower. |
| RedTilde | main ac87b7ae55f349febb83a7c28dc11004f6ed87a7; PRs 33 and 35 merged | Private. Main CI 41195289886 failed before any job step because of billing/spending limits. No hosted native qualification exists; the retained local x64 proof is narrower. PR 33 used the owner's recorded merge-check exception; this does not waive native/publication gates. |

## Artifact-only preparation and credentials

The 2026-10-31 exercises are complete as positive and negative implementation controls:

- [RedMonitor Prepare 41196277999](https://github.com/RedSalamanders/RedMonitor/actions/runs/41196277999) succeeded against original qualification 41147644322, version 0.1.60. Both ZIPs and complete receipts were downloaded and revalidated; release, installation and submission were skipped.
- [RedXe Prepare 41196280434](https://github.com/RedSalamanders/RedXe/actions/runs/41196280434) correctly refused failed qualification 41147447636 before any public write.
- [RedSalamander Prepare 41196282912](https://github.com/RedSalamanders/RedSalamander/actions/runs/41196282912) correctly refused failed qualification 41147854938 before any public write.
- RedPrism/RedTilde have no successful hosted qualification to select. Billing-blocked or invented run IDs cannot establish Prepare acceptance.
- DxUi is deliberately excluded from publication and Prepare.

Evidence is retained under Z:/RedSalamander.Perf/evidence/unified-ci/closeout-20261031. The verified RedMonitor
x64/ARM64 ZIP SHA-256 values are 7c72c3c5894972c21f20f88af5c5cceda6f46509820a7674bc87d096dc201350 and
1ce2cdb33c79e25000eb051b8b4d534f4dc65c732c09adafe78905f0e7d0ac98 respectively.

Repository secret metadata initially showed WINGET_TOKEN in RedSalamander and RedXe only. The current local gh
credential cannot inspect organization secrets (HTTP 403, missing admin:org scope). The owner explicitly requested
promoting the existing RedSalamander token to an organization secret. The trusted-main
promote-publication-credential.yml action checks that token's organization-secret permission, encrypts it directly
through gh stdin, and verifies selected access for RedSalamander, RedXe, RedMonitor, RedPrism and RedTilde only.
No plaintext secret value is exported or logged; existing repository overrides remain intact. Record its actual
execution result below. A missing permission stays an operator prerequisite; never grant broader scopes automatically.

## Execution, verification and Done criteria

Refresh each remote main, inspect ownership/dirty worktrees, and compare its full Git input identity with retained
ci-state before execution. Automatic unchanged failed inputs require the explicit retry action; never start a second
concurrent native batch or cancel active heavy work. Keep five quiet minutes, compiler-free PR/timer routes and
exact full-SHA engine pins. Use the real canonical project runners and active failure probes; a cross-build is not
native execution. Preserve test/production separation and the global AND barrier.

Debug/ASan, paired performance, interactive desktop, provider/device and product-specific runtime holds remain with
their existing owners. They are not closed by a Release batch or by this implementation split. No new sandbox,
foreground takeover, product visibility, paid-account change, dependency adoption or public release is authorized here.

Done requires complete applicable source/engine-bound hosted evidence across all six, current five-application
Prepare/credential readiness, six-of-six metadata coverage, real branch/security capability verification and updated
records. Actual public release and upstream winget submission remain separately selected manual actions; do not
publish merely to close this plan. Stop the affected qualification on invalid identity, failed/missing evidence,
unsupported hosting, ownership drift or an unreviewed dependency change; continue independent work.

## Implementation integration and credential execution - 2026-10-31

I55 is now immutable implementation history on main through [PR 180](https://github.com/RedSalamanders/RedSalamander/pull/180), merge a9c02b78847131e3dfdd1a2b08b0479d6b5ff526. Its required compiler-free CI, CodeQL and dependency-review checks passed. All six project adapters now use reviewed engine v1.0.6 source 19710a8aeac979a82e83bec82e8b866cee3d3deb. The native v1.0.6 acceptance items above remain open; no source- or engine-mismatched old receipt was promoted.

DxUi [PR 152](https://github.com/RedSalamanders/DxUi/pull/152), merge f2940cc265db79458b6615492779b839c5c1b94a, removed both SDK and gallery publication workflows; canonical fold PR 153 merged as be99b682ff67b847417b3dd27b56294a72e20d4e. GitHub's active workflow inventory confirms only the six project workflows (CI, formatting, main qualification, extended qualification, manual benchmark and compiler-free security), plus system-managed entries. No publisher remains. Local metadata validation now checks the existing independent executable and ports revisions without changing either pin; its 32 behavior controls and 26 documentation controls passed.

The other v1.0.6 implementation PRs and their canonical folds are merged: RedXe 69/70, RedMonitor 23/24, RedPrism 29/30 and RedTilde 36/37. Private implementation/fold PRs retain exact-head merge-check exceptions under the owner's closeout split; account-blocked checks remain failed and native/publication gates remain enforced.

[Credential promotion 41198028463](https://github.com/RedSalamanders/RedSalamander/actions/runs/41198028463) executed from trusted main a9c02b78847131e3dfdd1a2b08b0479d6b5ff526. The existing publication token authenticated successfully. GitHub then refused the read-only organization-secret permission preflight with HTTP 403: admin:org or the corresponding fine-grained Actions-secret permission is missing. Execution stopped before gh secret set, so no organization or repository secret was changed. No secret value was exported or logged. The owner explicitly chose to create the organization secret personally after this refusal. Organization-secret creation is therefore assigned to the owner, not completed or automatically retried; no broader permission is requested for the publication token. Existing repository overrides remain available as before.

The retained log is Z:/RedSalamander.Perf/evidence/unified-ci/closeout-20261031/organization-token-promotion-41198028463.log. Requested organization access remains exactly RedSalamander, RedXe, RedMonitor, RedPrism and RedTilde; DxUi is excluded. Credential authentication does not prove a public release, native winget installation, cleanup or upstream submission.

The owner-authenticated, read-only dependency inventory observed all six immutable default-branch trees with engine 19710a8aeac979a82e83bec82e8b866cee3d3deb. Its report is Z:/RedSalamander.Perf/evidence/unified-ci/closeout-20261031/owner-six-project-dependency-status.json. This confirms coordinated deployment using owner read access; it does not claim that the central workflow token can read the two still-private repositories, so the hosted six-of-six observer item remains open.

## Organization credential follow-through - 2026-10-31

The owner created the organization WINGET_TOKEN and then changed its access policy to all current public organization repositories except DxUi. The two private applications need separate work before they become public; their visibility and account capabilities remain unchanged. At 12:14 UTC, inherited-secret metadata (updated 12:13:38 UTC) confirmed access for RedSalamander, RedXe, RedMonitor and the public shared .github repository, with no access for DxUi, RedPrism or RedTilde. This matches the revised owner policy. Selection must be reconciled when a private project becomes public; it is not automatic publication readiness.

After rechecking that RedSalamander and RedXe were public and inherited the organization secret, the explicitly authorized repository WINGET_TOKEN overrides were deleted. Subsequent repository-secret listings confirmed both overrides absent. The retained metadata-only reports are organization-token-access-current.json and organization-token-overrides-removed.json under the existing closeout evidence directory. No token value was read, exported or logged. The remaining public application, RedMonitor, had no repository override.

The existing promote-publication-credential.yml path now performs a trusted-main, manual read-only authentication/scope check. The obsolete secret-writing promotion operation is removed because the owner has completed organization setup. Its actual PowerShell run block passed seven isolated controls: public_repo, repo, missing scope, missing scope header, rejected authentication, missing credential and multiline credential. The controls allowed only GET /user and checked that neither token nor account data appeared in diagnostics. actionlint accepted the workflow. These local controls are distinct from the live execution below.

The v1.0.6 RedXe qualification [41198036552](https://github.com/RedSalamanders/RedXe/actions/runs/41198036552), source 229689e298cfabf5efd5eb285e6b4a5589a8060a, reproduced the missing curl 8.23.0 and yyjson 0.13.0 version-database entries on both native platforms. Production stayed skipped. Its original failed log is RedXe-v106-41198036552-failed.log. RedSalamander 41198411091, DxUi 41198401034 and RedMonitor 41198030903 were still executing native test-profile builds when observed; no active heavy job was cancelled and none is recorded as a pass.

## Live credential verification - 2026-10-31

[RedSalamander PR 183](https://github.com/RedSalamanders/RedSalamander/pull/183), reviewed source f9a71a4939debcb5a799305ff3e3ebb42b538718, merged as e361efec1e27ce0a980334309c900c6f285161f5 after all three required compiler-free checks passed. The live manual [credential verification 41200876308](https://github.com/RedSalamanders/RedSalamander/actions/runs/41200876308) executed that exact trusted-main source. Its actual authentication/scope step passed. The job had no checkout, compiler or write operation, and no token/account data was printed or retained. This establishes authentication and declared public repository scope for the effective organization token; no fork creation, exercised write permission, native installation or upstream submission is claimed.

Post-execution metadata reconfirmed the organization secret's unchanged 2026-10-31T12:13:38Z update identity, access for the four current public repositories except DxUi, no access for the two private repositories, and no repository WINGET_TOKEN overrides in any of the seven repositories. Credential result, execution log and metadata are retained as credential-verifier-result.json, credential-verifier-execution.log and credential-post-execution-access.json under the existing closeout evidence directory. The shared contract update [engine PR 11](https://github.com/RedSalamanders/.github/pull/11) merged as ee96f1377304a343f91fb8520f758ca86ecce791; its Windows/Linux behavior and dependency checks passed. This documentation change leaves every deployed v1.0.6 pin unchanged.

RedSalamander's compiler-free static admission and all 46 local engine controls passed. Test-Changes.ps1 -Explain selected full native work conservatively for the workflow edit and retained four interactive entries as pending; no native or focus-taking tests were launched by that command. The explanation is retained as credential-affected-plan.json and credential-affected-plan.log. This does not waive the open native/runtime acceptance above. This proof-only follow-up changes prose/fragments, so it must preserve the merged verifier's native input digest and does not retry an existing admitted native identity.

## Public-project continuation - 2026-10-31

The owner explicitly requested completing I56 for the public projects only: RedSalamander, RedXe, RedMonitor and
DxUi. RedPrism and RedTilde remain private and unchanged, including their deployed v1.0.6 pins. Their account,
security, native and publication items above remain pending; this continuation does not close the whole six-project plan.

Current public acceptance checkpoint:

| Project | Original v1.0.7 native qualification | Artifact-only Prepare | Current disposition |
|---|---|---|---|
| RedSalamander | [41244955336](https://github.com/RedSalamanders/RedSalamander/actions/runs/41244955336), version 7.0.472: both regressions failed | Pending fresh successful qualification | Both test-enabled builds passed; x64 retained two Commands failures and ARM64 retained foreground-admission, FileOps and Viewer failures. The test gate and production were skipped. Fresh dual-architecture qualification and Prepare remain required. |
| RedXe | [41207884174](https://github.com/RedSalamanders/RedXe/actions/runs/41207884174), version 1.0.429 | [41211864521](https://github.com/RedSalamanders/RedXe/actions/runs/41211864521) passed | Both native regression/probe and production roles, ZIP hashes, actual ordering and downloaded publication plan independently verified. |
| RedMonitor | [41206180882](https://github.com/RedSalamanders/RedMonitor/actions/runs/41206180882), version 0.1.70 | [41208578017](https://github.com/RedSalamanders/RedMonitor/actions/runs/41208578017) passed | Both native regression/probe and production roles, ZIP hashes, actual ordering and downloaded publication plan independently verified. |
| DxUi | [41206683035](https://github.com/RedSalamanders/DxUi/actions/runs/41206683035), version 0.1.778 | Not applicable | Both native regression/probe and SDK consumer roles, ZIP/library hashes and actual ordering independently verified. No hosted publisher exists. |

Live ci-state records for the three completed projects still identify those exact original successful runs.
Later documentation-only mains retain their qualified native digest and engine; no version is restamped and
no rebuild or public release is performed for those prose changes. Release, native installation and upstream
submission remain skipped in both completed application Prepare runs. Local Full, Debug/ASan, interactive,
device/provider and broader performance obligations retain their existing owners.

The public projects are moving together to reviewed engine v1.0.7 source e32cf9f9b29f4e817decb09e1be44be7fc1a94de,
[engine PR 12](https://github.com/RedSalamanders/.github/pull/12), merge 904e5daf2dc29b9bc824a9cd9b623d71656c7a38.
It separates sandbox evidence from workspace diagnostic uploads in automatic and manual qualification. The original
failure combined both roots, calculated a Windows drive-relative common ancestor, and rejected external sandbox files.
The repair preserves the sandbox and every native/publication gate. All 47 local engine controls, Windows/Linux hosted
behavior controls, dependency review and eight workflow syntax checks passed. Native evidence must match each newly
deployed public pin; earlier v1.0.6 passes are retained history.

- [x] Deploy the exact v1.0.7 manifest/caller pins to all four public projects; retain both private main commits and v1.0.6 pins unchanged.
- [x] Reconcile and execute the public repair's local tooling/format/static controls without treating them as native acceptance.
- [x] Verify the four public rulesets require the same three compiler-free checks and retain the owner-only PR-merge emergency route.
- [x] Re-run the central compiler-free observer to four-of-four public coverage; retain the two private access refusals as incomplete all-six coverage.
- [ ] RedSalamander: fix current contract failures and complete both Release regression/probe branches, barrier, production and ZIP smoke.
- [x] RedXe: restore the independent pinned ports catalogue without changing either revision or lowering floors; complete the same native pipeline. Original 41207884174 passed both regression/probe branches, global barrier, production and ZIP smoke; retained evidence and all four ZIP hashes were independently verified.
- [x] RedMonitor: qualify the v1.0.7 deployment on both architectures, retaining its v1.0.6 success separately. Original run 41206180882 passed; downloaded canonical receipts, ordering and both ZIPs were independently verified.
- [x] DxUi: qualify both native regression/probe and SDK consumer branches on v1.0.7. Original 41206683035 passed; both SDK ZIP/library hashes, extracted-consumer smoke, canonical receipts and actual global ordering were independently verified. No publication or Prepare applies.
- [ ] Independently validate source/engine-bound descriptors, counts, hashes and job ordering for these four public projects.
- [ ] Complete artifact-only Prepare for RedSalamander from its current successful qualification; retain no public writes.
- [x] Complete artifact-only Prepare for RedXe from its current successful qualification; retain no public writes. Run 41211864521 passed; the downloaded plan, four ZIPs and portable-only winget selection were independently verified. Release, install and submit were skipped.
- [x] Complete artifact-only Prepare for RedMonitor from its current successful qualification; retain no public writes. Run 41208578017 passed and its downloaded plan/ZIPs were independently revalidated; release, install and submit were skipped.

The fresh RedMonitor v1.0.6 qualification 41198030903 passed both native roles and all six scenarios per architecture.
[Prepare 41203473510](https://github.com/RedSalamanders/RedMonitor/actions/runs/41203473510) passed for source
40db036f625a9746f50c6dfe508d6bde1c20ad51, version 0.1.68. Downloaded complete receipts and ZIP bytes were revalidated
with Read-CiPublicationPlan. x64 SHA-256 is de7316cb2cdf160ad9abb70b517c9fd7b3abad41600909117129b30582f6e0ce;
ARM64 is bb44fa7fe52d8124145ea7a70f7d2bb26ad8aebf614226a3d7743f701d2a94ad. Release, installation and submission
were skipped. This does not qualify the upcoming v1.0.7 identity.

The RedXe failure is a source-role mismatch, not a requirement to lower floors or make pins equal: the executable
checkout's older version database was being used for the newer manifest baseline. The repair restores independent
clean catalogue sources, selects them with --vcpkg-root and retains the existing tool, baseline and dependency floors.
Actual Git controls cover distinct revisions, warm restore, port metadata, dirty/foreign/non-clone refusal, invalid
identities, caller environment and deep port paths. Native dependency and runtime execution remain required.

RedSalamander's failed tooling checks included obsolete pre-unification matrix/schedule assertions, a retired plan
route, the former Dependabot layout, inline bootstrap details and winget logic now moved into tested modules.
The guards are reconciled to current authority while preserving required suites, manual-only diagnostics, immutable
pins, real native install receipts and owned cleanup. The existing I50 H6 foreground failure remains a real native gate;
its admission diagnostics now enter the case failure summary instead of being available only in a separate trace.
No case is removed or counted as executed after failed foreground admission.

Evidence for this continuation is retained beneath Z:/RedSalamander.Perf/evidence/unified-ci/public-acceptance-20261031.
The unrelated dirty review-remediation checkout is preserved. No active heavy workflow is cancelled and no private
repository, product visibility, account setting, credential or public release is changed.

### Public repair integration and local verification

RedMonitor [PR 25](https://github.com/RedSalamanders/RedMonitor/pull/25), merge
df1b3aacf37498e077dfa850e66f88edf8c7c72c, and its separate canonical fold PR 26, merge
7e3e8bdf991b174359537b3d9de9cae9096800b1, passed the normal three required checks. Its original v1.0.7
qualification 41206180882 is executing; x64 has actual six-of-six scenario execution and an active probe pass.
ARM64, the global barrier and production remain pending at this observation.

DxUi [PR 154](https://github.com/RedSalamanders/DxUi/pull/154), merge
07ff5741cc0cbcd10f7aa5e9e120d0c4b0c16d92, and canonical fold PR 155, merge
125dd9de766a861ab95ba6ca05863b763650b5ae, also passed normal checks. Native v1.0.7 run 41206683035 is
executing. Its v1.0.6 run 41198401034 completed both regressions, barrier and SDK/extracted-consumer roles
successfully; this historical pass does not replace v1.0.7 acceptance. No DxUi publisher was added.

RedXe [PR 71](https://github.com/RedSalamanders/RedXe/pull/71), source
81101ac3209e1af5256b9920d95768c3bec6cfd1, contains the independent catalogue repair and matching v1.0.7
callers. The complete independent tooling invocation and compiler-free Static adapter passed. Actual pinned
vcpkg dry runs resolved both x64 and ARM64 at curl 8.23.0, yyjson 0.13.0 and WIL 1.0.260126.7; executable,
baseline, consumer lock and dependency floors remain unchanged. Compiler detection in that dry run is not a
product build or native qualification. Original failed/incomplete-clone evidence is retained beside the final
resolution log; no incomplete clone was silently reused or removed.

RedSalamander's current Pester profile, excluding the RequiresBuildToolchain tag, finished with 1112 passed,
zero failed and three conditional skips: two require the product's pinned vcpkg checkout, and one requires a
built ProductUiTests.exe. Those prerequisites remain native obligations. TEMP and TestDrive were allocated inside the existing marked
sandbox. An earlier invocation used ordinary temporary paths and seven containment guards correctly refused
them; its failed receipt is preserved. The successful rerun changed no sandbox guard. Static admission passed;
affected planning conservatively selected native work and retained interactive obligations as pending.
These local checks do not establish native runtime acceptance or waive I50 H6.

### Public deployment and metadata checkpoint - 14:04 UTC

RedSalamander PR 186's reviewed source 4719744ed84ffd1b67b26ef2b94141318a55ca61 merged as
1f434930303bc878888df2787014d166d972b134; canonical fold PR 187 merged as
c0d5a4f6391991c37a17c7576b5e68fda07ad5aa. RedXe PR 71 merged as
59bdd293af016fb9440bb4a4c0435057e225be23 and fold PR 72 as
964cc69143f57b07a509b604ab253c806b1da693. Every merge used the exact reviewed head and all three normal
required checks, with no administrator override. RedXe native run 41207884174 is executing from its folded main.
RedSalamander's earlier v1.0.6 run 41198411091 remains active and was not cancelled; new candidates serialize behind it.

The public ruleset snapshot public-required-checks-current.json confirms active enforcement of checks / ci-gate,
security / codeql and security / dependency-review, with OrganizationAdmin bypass limited to pull_request.
No automation or native/publication bypass was introduced.

The original [central observer 41208002879](https://github.com/RedSalamanders/.github/actions/runs/41208002879)
read all four public immutable trees at v1.0.7. Its actual overall result is failure because the automatic central
token receives HTTP 404 for the two private siblings. Their unavailable rows remain explicit; the all-six observer
criterion is still open. The owner-authenticated, read-only GitHub CLI transport separately returned six-of-six
metadata coverage. It confirms unchanged private source d53625460ea7a177f02d4e666acac84e91505469 for RedPrism,
978c41fefddec1a1c64c2e09ac36dde91d02b70c for RedTilde, and unchanged engine
19710a8aeac979a82e83bec82e8b866cee3d3deb in both. No secret value was read and no private repository was changed.

RedMonitor's current run 41206180882 passed both six-scenario Release branches and active probes. Downloaded
regression receipts passed Test-Qualification -Phase Regression. Actual job timestamps prove both production jobs
started after the successful global barrier. Its x64 production ZIP independently passed receipt, size and SHA-256
verification: 82f28858e9fa7011c80599a2a46f8fc94457aaf2ea6b6bb640ac25bc249e5c5e, 2725178 bytes, version 0.1.70.
ARM64 production and current Prepare remain pending at this checkpoint. RedMonitor PR 27, merge
9aac0e5df4e9782b3390fbb50d5b12af374a568d, reconciles the credential specification without changing its native digest.

### RedMonitor v1.0.7 native acceptance

Original [qualification 41206180882](https://github.com/RedSalamanders/RedMonitor/actions/runs/41206180882),
source df1b3aacf37498e077dfa850e66f88edf8c7c72c, completed successfully at version 0.1.70 with the exact v1.0.7
engine. Both native Release test roles discovered and executed six scenarios, with zero failures/skips and active
failure-probe passes. Downloaded canonical receipt SHA-256 values match their regression references. The actual
global barrier completed after both regressions; both production jobs started later and passed ZIP smoke with
test mode disabled. Test-Qualification -Phase Complete independently accepted the downloaded descriptor,
regression/production receipts and ZIP bytes.

The production ZIP SHA-256 values are x64 82f28858e9fa7011c80599a2a46f8fc94457aaf2ea6b6bb640ac25bc249e5c5e
(2725178 bytes) and ARM64 50caf0a11e63cdff05770526ec5dc0692e1754771465877c4fac65b838c5f107 (3127817 bytes).
Proof files are RedMonitor-v107-independent-artifact-proof.json and RedMonitor-v107-ordering-proof.json under
the public-acceptance evidence directory. Native evidence and ZIPs are retained there separately from the
historical v1.0.6 receipts.

RedMonitor's credential documentation PR 27 and separate canonical fold PR 28 are merged; current main is
7823b333908dd120382bf86ce474411d3ff3596e. Their prose/fragment changes preserve native digest
5eb7ec9cce22ba51faf11fbf646987661efa4127a9533748f54b25af8ce40bad.

Manual [Prepare 41208578017](https://github.com/RedSalamanders/RedMonitor/actions/runs/41208578017) passed against
qualification 41206180882 from trusted main 7823b333908dd120382bf86ce474411d3ff3596e. The downloaded prepared
plan passed Read-CiPublicationPlan, including both original production ZIP hashes/sizes above and exact source,
run, engine and version binding. Actual release, install and submit jobs were all skipped. The separate local
proof is RedMonitor-v107-prepare-proof.json; prepared-publication bytes, job metadata and execution log are retained.
This completes RedMonitor's public I56 Release/Prepare subset, without claiming Debug/ASan, live ETW, native
winget installation, exercised write permission or upstream publication.

The subsequent prose/fold [CI run 41208545297](https://github.com/RedSalamanders/RedMonitor/actions/runs/41208545297)
succeeded and explicitly retained qualification 41206180882 with no native work dispatched. Its original log is
RedMonitor-docs-no-native-coordinator.log. The two credential-documentation merges therefore did not compile the
same native inputs again; this is observed exclusion/reuse behavior, separate from the intentional test/production roles.

### RedXe restore/build confirmation

Original v1.0.7 [run 41207884174](https://github.com/RedSalamanders/RedXe/actions/runs/41207884174), source
964cc69143f57b07a509b604ab253c806b1da693, passed the actual test-enabled Release restore/build step on x64
at 14:13:49 UTC and ARM64 at 14:15:41 UTC. This confirms the original catalogue blocker is repaired on both
native hosts without changing the independent tool/baseline revisions or manifest floors. Both regression/probe
steps are still executing at this checkpoint; no production, complete qualification or current Prepare pass is claimed.

The ARM64 regression subsequently passed at 14:25:54 UTC: 15 discovered/executed suites, zero failures/skips and
an active failure-probe pass. Downloaded normal-suites.json and completed.json match their retained canonical
SHA-256 references; the suite list is complete and unfiltered. x64 remains executing, so production is still gated.
These are explicit suite counts, not invented per-case totals. Frozen version is 1.0.429 and native digest is
634ca46f6b3f35ddace6732895f3a5bd1c1d62deac2ea1ee54dd59ca18a3be9f.

x64 subsequently passed the same 15 unfiltered suites with zero failures/skips and its active probe. Its original
hosted log also confirms the complete independent tooling invocation, real filtered Git transport and long-port-path
controls passed on the native host. Both downloaded regression receipts passed Test-Qualification -Phase Regression;
their canonical JSON hashes were independently verified. Actual job ordering passed RedXe-v107-ordering-proof.json:
both regressions finished before the global gate, and both production jobs started afterwards. Production ZIP smoke
and complete artifact/Prepare acceptance are still pending at this checkpoint.

### DxUi v1.0.7 native acceptance

Original [run 41206683035](https://github.com/RedSalamanders/DxUi/actions/runs/41206683035), source
07ff5741cc0cbcd10f7aa5e9e120d0c4b0c16d92, completed successfully at version 0.1.778 with exact v1.0.7 engine
and native digest dea3fbb5054206fc2584ccf11079c6b0ba04c42b15d5eaaa1dbd841b431ff9ba. Both test-enabled
Release builds, regression/probe branches, the global barrier and production SDK/extracted-consumer roles passed.
No DxUi Prepare or publisher exists.

ARM64 subsequently passed all 21 native suites with zero failures/skips and an active failure-probe pass. x64's
23 comprise those 21 suites plus MenuResourceScaling and MenuTextLayoutResources. Both regression receipts passed independent Regression validation;
canonical JSON references were downloaded and hash-verified. The actual global barrier passed before either
SDK production job started, as recorded in DxUi-v107-ordering-proof.json. Downloaded receipts and both original
SDK ZIPs passed independent Complete validation. The SDK smoke records bind the extracted library bytes, source,
compiler, API revision 4 and archive hashes; test mode is disabled, tests are absent, and native consumer execution,
first-party warning controls and public-header closure passed on both platforms.

| Qualified internal SDK archive | Bytes | SHA-256 |
|---|---:|---|
| DxUi-SDK-0.1.778-x64.zip | 44490412 | bfb089bbed0c66b44e590e8857131baf1937d07d48eb7f544e8fb705ad86f32f |
| DxUi-SDK-0.1.778-ARM64.zip | 44525005 | 0e2ddcbf0b8a062dddf73feb91269a3c455f591528a39ab9279239e55a407e2f |

DxUi-v107-independent-artifact-proof.json records both archive/library hash checks. Public API header counts are
385 on x64 and 374 on ARM64. This closes DxUi's public I56 native subset without adopting its producer pin in
any consumer or creating a publication route.

### Public credential refresh

Trusted-main, read-only [verification 41209935675](https://github.com/RedSalamanders/RedSalamander/actions/runs/41209935675)
passed on c0d5a4f6391991c37a17c7576b5e68fda07ad5aa. The effective organization token still authenticates and
declares public repository scope. Fresh metadata confirms the unchanged 12:13:38 UTC secret update identity,
sharing with RedSalamander, RedXe, RedMonitor and .github, exclusion of DxUi and the two still-private applications,
and zero repository WINGET_TOKEN overrides. Only metadata and bounded verifier evidence were retained; no
secret value or authenticated account response was exported. The operation exercised no write permission and
changed no credential, visibility or publication state. Native installation and upstream publication remain separate gates.

### RedXe v1.0.7 native acceptance

Original qualification 41207884174 completed successfully on source 964cc69143f57b07a509b604ab253c806b1da693,
version 1.0.429. Both native architectures executed all 15 ordinary regression suites with no failures/skips,
passed active failure probes and then passed the global AND barrier. Both production profiles disable test mode
and passed clean-extraction ZIP smoke. The downloaded descriptor, canonical evidence references, regression and
production receipts, sizes and SHA-256 ZIP bytes passed independent Complete validation.

| Qualified archive | Bytes | SHA-256 |
|---|---:|---|
| RedXe-1.0.429-x64-Portable.zip | 4557066 | 31cc81d88a59a0c3c956a06c33ae8ab0c6445fef4633607f749658f4bd59d36e |
| RedXe-1.0.429-x64-Symbols.zip | 21888493 | 36072d3a4ff15c78987e2b1cfdf5a04e521f408c0ebb3f7eead260cb62162384 |
| RedXe-1.0.429-ARM64-Portable.zip | 5428725 | 08905379097149fd74a1d1496df7bfa96d72a03cce3e08ebec17a5384b9ee5b3 |
| RedXe-1.0.429-ARM64-Symbols.zip | 21155295 | 2dc8e2290aa69e11bc1afa3626d2f8393d886b347058da3cd6aa7a3fc1d9511a |

Proofs are RedXe-v107-independent-artifact-proof.json and RedXe-v107-ordering-proof.json. Manual artifact-only
[Prepare 41211864521](https://github.com/RedSalamanders/RedXe/actions/runs/41211864521) passed against this original
qualification on trusted main 964cc69143f57b07a509b604ab253c806b1da693. Read-CiPublicationPlan independently
revalidated all four original ZIP hashes/sizes and the frozen source/run/engine/version. The generated winget
installer selects exactly the two portable ZIPs with their matching hashes and excludes the symbol ZIPs.
Actual release, install and submit jobs were skipped. Downloaded bytes, job metadata and log are retained;
RedXe-v107-prepare-proof.json records the result. This closes RedXe's public I56 Release/Prepare subset without
claiming native winget installation, exercised write permission or upstream publication.

### RedSalamander native regression repair in progress

The completed x64 job 124529302469 in original v1.0.6 run 41198411091 retained an actual failed result: 2702
cases total, 2622 passed, 12 failed and 68 conditionally skipped. Eight failures were obsolete tooling guards
already repaired by PR 186. Native failures were search_service_multi_client_and_rebuild_control,
cmd_pane_fileops_conflict_close_hides_escape_cancels_snapshot, FileOps_DecisionMirror and the interactive
ViewerImgRaw parent foreground/focus restoration boundary. Commands admitted and passed 961 cases, so this
observation does not reproduce the earlier all-case foreground admission failure. ARM64 remains independently
required. The old combined evidence uploader failed; its original full x64 job log is preserved as
RS-v106-x64-regression-failed-raw.log. A classification rerun also encountered a compiler-host Git fixture failure;
its initial invocation passed, and neither result is silently discarded.

The repair reuses one raw synchronous fixture connector for slow-partial and occupied-pipe cases, allowing only
transient connection errors within the existing scaled deadlines. It removes the false assumption that a single
WaitNamedPipe call waits while no listener instance exists. The parent viewer performs one admitted foreground
request, then bounded read-only observation with identity/input/foreground interference refusal; exact saved focus
is still mandatory. File Operations assertions remain intact. Their case summaries now retain the decision-mirror
step reason and short-viewport window/task/layout witnesses so the next failed run is diagnosable even without a trace.
The old short-viewport failure constructed its message in the same call that collected the witnesses; C++ argument
evaluation order could therefore print their initial zero values. The repaired check collects the complete condition
before formatting its diagnostic. Those old zero values alone are not evidence that the live task or popup disappeared.

The actual connector, new deterministic delayed-listener case, desktop ownership predicates and existing noninteractive ownership case were extracted from
the candidate sources and compiled with native MSVC 14.52.37025 under /Wall and the existing reviewed native notice
policy. The focused executable passed 29 checks with zero warnings/errors. Replacing only the connector with the
old single-WaitNamedPipe implementation made both missing-listener and delayed-instance controls fail (exit 1),
while the 27 ownership/event checks still passed. This proves focused test sensitivity, not GUI restoration or product
qualification. The initial fixture-extraction failure and external-header notice outcomes remain in the tool transcript;
their original scratch files were later swept before archival. They are not represented as retained original raw files.
The corrected extraction and existing Build/NativeBuildPolicy.targets notice policy were used for the passing run.

All 213 existing TestHarnessSourceContracts checks passed with zero failures/skips in the marked sandbox. Compiler-free
Static admission, the 16 workflow syntax checks, inventories and specification consistency passed with zero blocking findings.
clang-format 22.1.3 and changelog validation passed. Source,
fixture, compiler and control receipts are under the continuation evidence root. Both full native architectures,
the two remaining File Operations outcomes, production ZIPs and RedSalamander Prepare remain open. No active
heavy run was cancelled, no test was removed, and the unrelated review-remediation checkout was not modified.

The repair integrated through PR 190 (reviewed c652e76a2e66461f667b9dbfdb280a180479e256, merge
5cb42723073f8219d79ab14c513a3822c0092e0c) and separate fold PR 191 (merge
94bd4cb66ac2f097b5f5092b9979e60deb16d1c4). Both exact heads passed all three normal required checks without
bypass. The fold preserved native digest 7acb4b6631d438e0567486ad549d77f58ad461ed2146c03b72b129416feadcd2.
Current-main candidate 41216506783 was submitted after five quiet minutes and remains behind old ARM64 regression
41198411091. A queued admission is not a test pass; neither production nor Prepare is eligible yet.

After discovering the disposable local fixture files had been swept, the 29 focused checks and old-connector
negative control were rerun on committed folded main 94bd4cb66ac2f097b5f5092b9979e60deb16d1c4. The result was
again 29 passed/zero warnings or errors; the old connector failed exactly the two listener checks with the other
27 checks passing. The generated candidate/control C++ SHA-256 values match the earlier reported values. Seven
source/log/receipt files were copied and hash-verified into RS-native-harness-fixture under the continuation evidence
root before the live owner exited; archive-manifest.json identifies this as a fresh rerun rather than reconstructed
original evidence. These receipts still do not qualify the product or GUI restoration.

### Explicitly approved obsolete-run cancellation

After the old x64 branch had failed and ARM64 had spent more than three hours in regression, the owner explicitly
approved cancelling only run 41198411091. The maintainer verified its original source
a9c02b78847131e3dfdd1a2b08b0479d6b5ff526 and workflow identity before requesting cancellation once. GitHub
reported the actual final result as cancelled: x64 failed, ARM64 cancelled, no successful production. This is one
recorded owner exception to the default active-heavy-work preservation rule, not a native or publication bypass.
No other run was cancelled under this authorization.

The original complete x64 log (1390556 bytes), available cancelled ARM64 log (289356 bytes), before/after run and job
metadata, and scoped authorization record are retained under the continuation evidence root. The old uploader
retained only its admission artifact; cancelled ARM64 execution is unavailable acceptance evidence, never a pass.
Queued stale candidates then exited through admission with regression, barrier, production and completion skipped;
RS-first-stale-admission-jobs.json records this observed no-build behavior. Only the current source/engine batch
may proceed to full native qualification.

All nine stale candidates (41201296861, 41201961077, 41202473468, 41208769573, 41213619407, 41214206364,
41215741126, 41216506783 and 41218502475) were individually verified: only admission executed; every regression,
barrier, production and completion job was skipped. RS-nine-stale-admissions-proof.json and their retained job
metadata establish zero native compilations for those queued entries.

Original current-engine run 41219244102 admitted source 508e2dd6a8c53c4d4acca6501a46a87a1fac4a44 at 16:47 UTC,
with native digest 7acb4b6631d438e0567486ad549d77f58ad461ed2146c03b72b129416feadcd2 and frozen version
7.0.461. Its downloaded admission descriptor matches the reviewed v1.0.7 engine. Both native test-enabled Release
branches are executing; no regression, production or Prepare success is inferred from admission.

Both native test-enabled Release builds subsequently passed (x64 at 17:42:05 UTC and ARM64 at 18:10:28 UTC).
RedSalamander-v107-both-builds-pass.json retains the job/step witnesses. Both regression/probe branches remain
in progress; production and Prepare are still blocked by their unfinished runtime acceptance.

### Remaining File Operations regression expectations

Run 41219244102 subsequently failed x64 regression: 2704 checks, 2635 passed, two failed and 67 skipped.
Tooling passed all 1115 checks; Compare/search passed 254 with 30 skipped; the Viewer suite passed.
The two failures are `cmd_pane_fileops_conflict_close_hides_escape_cancels_snapshot` and
`FileOps_DecisionMirror`. The failed-run uploader retained 69206786 bytes of canonical x64 evidence,
independently downloaded beside the complete 1402316-byte job log. ARM64 remains executing; no
production, active-probe or Prepare success is inferred from a successful build or partial suite.

Source review found both cases still assumed the previous action order. The existing engine
`ConflictActionPolicy::FinalizePresentation` moves Cancel to the final primary position; the popup
places More before those actions; the modeless alert places its close affordance after all actions.
These are existing requirements in UI_FileOperationsPopup.md, not changes to publication gates or
product behavior. The repair preserves exact task/generation focus and safe default/Escape semantics,
checks every reverse step from Cancel through the primary actions to More plus forward traversal,
and covers the mirror's close affordance in both Tab directions and after focus returns. The full
native run, production ZIPs and Prepare remain open until actual current-source execution succeeds.

The noninteractive native action-order fixture compiled with MSVC 14.52.37025, `/Wall`, `/WX-` and the
five existing reviewed notice exceptions, with zero warnings/errors. All 19 checks passed against
the extracted actual policy, real AlertOverlay header and unchanged pinned DxUi traversal with an
adapted control-tree boundary. Both obsolete expectations were independently rejected. This is model
evidence, not native GUI/painting/UIA or hosted qualification. Source, compiler output, executable,
results and the reproducer were copied and SHA-256 verified into durable evidence while its owner
was alive; preliminary missing-include/Unicode fixture compilation failures remain separately retained.
The existing test-harness source-contract suite passed all 213 checks with zero failures/skips.
Static/workflow validation, clang-format 22.1.3, changelog and whitespace checks passed. Affected
and PrePush explanations exited NOT_EVALUATED (2), retaining all applicable local obligations and
four interactive groups; no desktop takeover or local GUI qualification occurred. The self-test
guide's obsolete native-PR/nightly/weekly descriptions are reconciled with the existing unified
policy and current manual-only legacy entrypoints; sanitizer and Full acceptance are preserved.

### ARM64 diagnostic follow-through

[PR 195](https://github.com/RedSalamanders/RedSalamander/pull/195) merged the action-order repair as
4e9c773c93abeda7c2197e8caa4d6e3fbc29008f; canonical fold PR 196 merged as
fe402964573357fb031280893de89e2abf11a891. Both exact heads passed the three required GitHub checks,
without an administrator override. The fold's optional external review reported missing trail approval
and no blocking findings; its exact generated fragment fold was independently reviewed. I55's blob
remains f4a767eab9599c04f6acdb7852a1139f589033dd.

The owner was asked separately about cancelling superseded run 41219244102. No answer had arrived
when its ARM64 branch finished naturally on 2026-10-31 at 21:04 UTC. The owner's later 22:12 UTC
approval covered only 41219244102; live verification confirmed that run was already completed and
failed, so no cancellation was requested or transferred to another run.
The actual aggregate is failed: 2704 checks, 1674 passed, 971 failed and 59 skipped. Tooling passed
1115/1115 and Compare/search passed 260 with 24 skips. Commands reported 0 passed/968 failed because
foreground admission was refused before case execution (hotkey-activation-refused, sent=2); these
are not 968 independently executed case defects. ViewerPE Interactive also reported owned-window
activation failures. FileOps failed the known mirror-order expectation and
R4A19_DiscoveryIndependentVolumes (overlap=0, 16 MiB copied by each task, isolated 1.219/1.203 seconds,
concurrent 2.328 seconds against the unchanged 1.645650-second gate).

The retained log also reports 968 focused Commands retry attempts after the initial foreground
admission failures, two FileOps retries and one ViewerPE Interactive retry. These are observed retry
counts, not measured per-retry durations or proof that every minute of the long run had the same cause.

The complete 2111184-byte ARM64 job log and 42806930-byte canonical evidence artifact were retained
under public-acceptance-20261031, separately from x64 and every newer candidate. No crash or timeout
is inferred from the long overall run. The preceding live-log request returned BlobNotFound and is
retained as an unavailable-log observation, not a test verdict.

The independent-volume fixture inherited the product's default Queue admission and never selected
Parallel. It now explicitly owns Parallel before either task starts and restores the exact previous
mode on phase transition and cleanup, including failure/cancellation, without persisting settings or
rescheduling live work. Exact tree/byte checks, overlapping progress, the 1.35 ratio and 30-second
ceiling are unchanged. The foreground helper now uses an owned registered Alt+F24 shortcut, retains
the 500 ms bound, refuses held/unowned/no-activation input, releases only inserted keys on partial
insertion/release, and records the actual SetForegroundWindow BOOL. Its native control checks both
keys at dispatch, both released afterward, exact hook/registration cleanup and no menu side effect.
Actual Windows ARM64 success remains required; a changed protocol or model pass does not prove it.

A local native fixture compiles the actual test-enabled helper header plus extracted input cleanup,
queue admission and phase restoration. Its 27 behavioral checks passed with zero warnings/errors,
using MSVC 14.52.37025 and the five existing reviewed notice exceptions. Win32 input and owner/task
boundaries are adapted: no window, real input, native ARM or throughput qualification is claimed.
Source/compiler/executable/results/reproducer bytes were archived and SHA-256 verified before owner
exit; the initial rejected compile (including a caught WIL scope-exit misuse) remains retained.
The updated test-harness source-contract suite passed 213/213 with no failures/skips; compiler-free
Static/workflow/tool/spec validation reported zero blocking findings. Pinned clang-format 22.1.3,
changelog and whitespace checks passed. Local interactive and hosted acceptance remain separate.

Run 41235457184 admitted the preceding folded source fe402964573357fb031280893de89e2abf11a891,
native digest 6974c9313427abb7131bfc9aca65286776e35620dad5f00607a2158b9c69d961, version 7.0.468.
The owner separately approved cancelling only that run after the ARM repairs were merged. Fresh
identity verification preceded one normal cancellation request. GitHub confirmed its actual final
result as cancelled: ARM64's test build had passed using existing dependency caches, x64's build
was interrupted, and neither regression/probe branch qualified. The completion job explicitly
refused cancelled qualification; production never executed. Both available raw job logs (175975
x64 and 191088 ARM64 bytes), the cancelled finalizer log, full run/artifact metadata and 92
downloaded artifact files are retained with SHA-256 manifests. This is a second precisely scoped
owner cancellation exception, not authority to cancel another run or bypass an acceptance gate.

[PR 197](https://github.com/RedSalamanders/RedSalamander/pull/197) merged those repairs as
cd7f31226bdc8ce94f7c7baf379a3041be98d51c; canonical fold
[PR 198](https://github.com/RedSalamanders/RedSalamander/pull/198) merged as
eb779e0bd83694492cd1717bb39eaff3cdcee7cb. Both exact heads passed all three required checks.
The fold's optional external review reported missing trail approval and no blocking findings.
The generated fold was independently reviewed and merged normally, without an administrator override.
The fold preserves native digest 8dc114ddee0c8b712991a07c6685351e66b50643e56d7ef322af7f29c8c3aa22.
After five continuous quiet minutes, coordinator 41244534379 submitted candidate 41244955336 for
that reviewed main. Its actual admission at 22:19 UTC matches the source, engine, 1402 meaningful
inputs and native digest above, freezing version 7.0.472. At that checkpoint both native jobs were executing; successful
regression, production and Prepare remained pending. ARM64's test-enabled Release build passed at
23:38:08 UTC and x64's at 23:50:57 UTC; both architectures successfully saved their dependency
and Terminal caches before starting regression. RS-41244955336-both-builds-passed.json retains
the actual job/step witnesses. These build passes do not substitute for the unfinished tests.
Two more superseded candidates, 41234747202
and 41244527076, independently showed admission-only success and all four native/completion jobs
skipped. Together with the earlier nine, eleven queued entries performed zero native compilations;
RS-eleven-stale-admissions-proof.json retains these witnesses.
An independent Online Ghostty preflight against that exact source returned update-observed, with
the unchanged canonical lock hash dfd2d6bdf1b9006615b25e9ee75a50320da521ed2c252653d5febbd489b8b147.
This read-only observation does not replace the future hosted artifact-only Prepare.

Fresh read-only publication credential verification 41234037441 passed on trusted source
3b6a4fe718de0306f82a8f019695b833e65949c4 at 19:24 UTC, exercising authentication/declared public_repo
scope only. Metadata confirmed one inherited token and zero overrides in each public application,
and neither token nor override in DxUi. No write permission or publication was exercised. GitHub
default CodeQL setup is not configured in all four public repositories; the shared compiler-free
security workflows remain active. New documentation-only mains RedXe c61861ca771ac0c224273b47df3ccf25b5dad86a
and DxUi 5f31f2b3fcee2528c5a32c83285ee1d656019a26 retain the exact qualified native digest and engine;
their existing qualification/Prepare evidence remains applicable. Private projects are unchanged by this work.

### Native fixture-protocol follow-through - 2026-11-01

Run 41244955336's x64 regression failed with 2704 required checks: 2639 passed, two failed and 63
skipped. The normal File Operations suite passed 295 with 27 skips, including the repaired mirror
and independent-volume controls; Viewer and all 1115 tooling checks passed. Commands reported
960 passed, two failed and six skipped. The current raw job log (1405304 bytes), 77209391-byte
canonical artifact, complete initial/retry records and a SHA-256 manifest of 16494 retained files
are preserved separately from previous runs. At that checkpoint ARM64 was still executing; no production, active
probe or Prepare pass was inferred.

The short-viewport failure again focused the forward footer target instead of the preceding
published action. Source inspection found the pinned retained host reads its cached modifier mask,
updated by key messages; the fixture changed only the separate Win32 thread keyboard table.
The repair routes balanced owned Shift messages, checks the actual retained mask before Tab,
requires one native Tab delivery and cleared routed Shift afterward, and preserves exact action
identity, positive scroll, visible UIA bounds/chrome, task generation and native foreground/focus.
The new debug-snapshot field is test-only; no global input is injected by this routed journey.

The warm-quiescence case's initial trace was quiet=true, armed=true, queued=false, paintsAtReturn=0
and renderDelta=0. Its focused retry passed; that repeat does not erase the initial failure or prove
a product repair. The independent late control assumed a one-millisecond timer was ready after a
fixed twenty-millisecond sleep. It now observes real timer readiness without dispatch, bounded by
the same original deadline, and reports actual timer/wait errors. The existing five 81 ms trials,
final drain/resample, real-paint assertions and timeout remain unchanged.

An isolated native x64 fixture passed 35 checks with zero warnings/errors, including the existing
19 action-order checks. It compiles the actual snapshot header, candidate/old routed protocol,
pinned modifier/traversal methods and warm-quiescence helper/readiness control. Native message-only
timers deliberately delayed to 120 ms reject the old twenty-millisecond assumption; removing only
the helper's final drain is independently rejected. Deadline expiry, timer/wait failures and early
routed-modifier cleanup remain failures. Pane counters and input/host boundaries are adapted: no
visible product window, global input, UIA, real pane rendering, native ARM or full hosted qualification
is claimed. Source/compiler/executable/reproducer bytes were archived and verified before owner
exit; rejected fixture compiles (missing canonical include paths, callback type, baseline entrypoint
and WIL address-of misuse) remain retained. Test-harness source contracts passed 213/213 without
failures/skips; compiler-free Static validation passed with zero blocking findings and the four
C++ files use pinned clang-format 22.1.3. Affected and PrePush Explain each exited 2 (NOT_EVALUATED),
retaining four interactive groups as pending and no PR equivalence for local native obligations.
Neither explanation launched product builds or tests. Full current-source hosted acceptance remains required.

RedXe's later documentation-only PR 74 merged as 3a8b3b19be24682ecc386e1204eac2f3fc438d4f.
Its recomputed native digest remains 634ca46f6b3f35ddace6732895f3a5bd1c1d62deac2ea1ee54dd59ca18a3be9f
with engine e32cf9f9b29f4e817decb09e1be44be7fc1a94de; live ci-state still identifies original
successful qualification 41207884174. Its existing qualification and Prepare remain applicable.

### Original qualification terminal outcome - 2026-11-01

Original run [41244955336](https://github.com/RedSalamanders/RedSalamander/actions/runs/41244955336)
completed **failure** at 02:28:50 UTC on source `eb779e0bd83694492cd1717bb39eaff3cdcee7cb`.
Both test-enabled Release builds passed, but both regression jobs failed. The test gate and production
were skipped and the completion job failed. The earlier executing observations above describe their
respective checkpoints, not the terminal result.

ARM64 reported 2704 checks: 1680 passed, 970 failed and 54 skipped. Commands reported 0 passed and
968 failed because notified foreground handoff was refused before case execution (hotkey-activation-refused,
sent=4); its 968 focused retry attempts also failed. File Operations reported 291 passed, one failed and
30 skipped: `R4A19_DiscoveryIndependentVolumes` completed both 16 MiB copies but observed no overlap,
with isolated times 1.140 and 1.203 seconds and concurrent 2.312 seconds against the unchanged 1.624050-second
gate; its one retry also failed. ViewerPETests.Interactive failed with exit code 1 in both initial and retry
execution; the retained output identifies the ViewerSpace keyboard test's owned-window activation assertion.
Compare reported 260 passed and 24 skipped; tooling passed 1115/1115. These failures remain original evidence,
not proof of a single common root cause or of successful subsequent repairs.

The raw x64 and ARM64 job logs, completion log, run/job/artifact metadata, original artifact ZIPs
(13065637131 and 13065969559), extracted ARM64 aggregate and Viewer output, and SHA-256 manifest are retained
under `Z:/RedSalamander.Perf/evidence/pr200-201-review-20261101/original-main-41244955336/`. Fresh successful
current-source qualification on both architectures, the active probes and production roles, and artifact-only
Prepare remain required. No new qualification, release or publication is claimed.
