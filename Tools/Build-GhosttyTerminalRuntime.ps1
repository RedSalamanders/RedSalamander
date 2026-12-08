<#
.SYNOPSIS
Builds and verifies the locked Ghostty private Terminal runtime.

.DESCRIPTION
Invokes the lock-driven Ghostty lifecycle module. Product mode consumes the canonical tracked lock and alone may publish .build\TerminalEngine\Product plus its generated pairing header. Candidate mode requires an explicit lock and output below .build\TerminalEngineUpgrade and cannot write Product or a pairing header.
Authenticated dependency fetches share one disposable bootstrap cache; each package remains hash-verified and the session cache is removed on success or failure.

.PARAMETER Platform
Selects the x64 or ARM64 runtime architecture.

.PARAMETER Force
Rebuilds the runtime even when the selected output and its complete identity pass validation.

.PARAMETER Offline
Forbids downloads and requires all locked source and toolchain inputs to exist in the selected lifecycle cache.

.PARAMETER CandidateLockPath
Enables candidate mode with an explicit lock file below .build\TerminalEngineUpgrade. Candidate mode never falls back to the canonical product lock.

.PARAMETER CandidateOutputRoot
Requires the candidate output root below .build\TerminalEngineUpgrade. It must be supplied together with CandidateLockPath.

.PARAMETER PassThru
Returns the parsed terminal-runtime-identity object instead of only writing a status message.

.OUTPUTS
With -PassThru, a PSCustomObject containing the verified runtime identity. Otherwise no pipeline output.

.NOTES
Prerequisites: PowerShell 7, Git, the canonical schema, the selected lock, locked source/toolchain caches or network access when not offline, and the reviewed overlay/notices. Side effects: Product mode may update .build\TerminalEngine; candidate mode may update only .build\TerminalEngineUpgrade. Native children are kill-on-close contained. An exact independently owned output blocks replacement and is never killed.

The delegated lifecycle uses runtime identity schema 6 for release archives, preserves schema 5 for Git candidates, and keeps pairingContract = 'generated-raw-sha256-v1'. GhosttyRuntimeLifecycle.psm1 owns Get-TerminalRuntimeIdentityHeaderText, $generatedIdentityHeader publication in Product mode, and $expectedLicenseHashes verification.
Zig bootstrap, build, and fetch caches use explicit per-child repository-local environment paths, preserving caller variables.
The lock's Zig archive for this machine's OS architecture is used: native aarch64 Zig on ARM64 hosts, never the x86-64 build under emulation.
Native child processes have a default 30-minute exit deadline and a 120-second post-exit output deadline. On timeout the builder logs a snapshot of the contained process tree, terminates only that tree, and fails.
Archive downloads use curl's transient-error retries with at most three retries, a two-second delay, a 20-second connection deadline, and a 360-second retry-start window. Ordinary source archives have 120 seconds per transfer and a 540-second process deadline. The pinned Zig toolchain archive has 3,600 seconds per transfer and a 4,020-second process deadline. Curl stops a Zig attempt if its rate stays below 1,024 bytes per second for 120 seconds. Offline behavior and all archive/toolchain hash checks remain required.

Owned temporary-cache cleanup retries I/O/access failures up to 20 attempts with 250 ms delays. A failed fetch retains its original error when cleanup also fails; independently owned processes are never terminated.
Native-command and lease progress goes to the information stream, including periodic waits and post-exit output drainage. Captured native stdout/stderr stay separate and unchanged; progress does not print arbitrary URI arguments.

.EXAMPLE
.\Tools\Build-GhosttyTerminalRuntime.ps1 -Platform x64 -Offline -PassThru

.EXAMPLE
.\Tools\Build-GhosttyTerminalRuntime.ps1 -Platform x64 -CandidateLockPath .build\TerminalEngineUpgrade\candidate.lock.json -CandidateOutputRoot .build\TerminalEngineUpgrade\Candidate\x64 -Force -PassThru
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateSet('x64', 'ARM64')]
    [string]$Platform,

    [switch]$Force,

    [switch]$Offline,

    [string]$CandidateLockPath,

    [string]$CandidateOutputRoot,

    [switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$ghosttyLifecycleModule = Join-Path $repoRoot 'Tools\TerminalEngine\GhosttyRuntimeLifecycle.psm1'
Import-Module $ghosttyLifecycleModule -Force -ErrorAction Stop

Invoke-RSGhosttyRuntimeBuild `
    -RepoRoot $repoRoot `
    -Platform $Platform `
    -Force:$Force `
    -Offline:$Offline `
    -PassThru:$PassThru `
    -CandidateLockPath $CandidateLockPath `
    -CandidateOutputRoot $CandidateOutputRoot
