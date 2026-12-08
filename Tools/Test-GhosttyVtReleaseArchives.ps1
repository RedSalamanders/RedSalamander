<#
.SYNOPSIS
Verifies and stages the reviewed independent libghostty-vt release archives.

.DESCRIPTION
Checks the signed checksum manifest and both detached archive signatures with the Ghostty release key, then checks a second download of each signed file.
Extracts fresh repository-local source and offline Zig package trees and verifies the reviewed member and license identities.
Compares every retained Git member and the complete reviewed pruning list. Verifies and applies the private overlay, then checks the complete patched inventory.

.PARAMETER DownloadRoot
Repository-local .build directory containing the source and dependency tarballs, SHA256SUMS, and all three .minisig files.

.PARAMETER RepeatDownloadRoot
Separate repository-local .build directory containing independent downloads of the same two archives and SHA256SUMS.

.PARAMETER MinisignPath
Path below .build to the reviewed Minisign 0.12 executable for Windows.

.PARAMETER UpstreamGitPath
Bare Git repository below .build containing the exact verified upstream tag, commit, and tree.

.PARAMETER DestinationRoot
New directory below .build for authenticated source and dependency staging. Use a fresh directory after an interrupted or failed stage.

.OUTPUTS
The release tag, exact Git identities, signed checksum digest, and verified source and package roots.

.NOTES
Requires PowerShell 7, Git, and Windows tar.exe. The command performs no downloads. It writes extracted files only under the supplied staging root and leaves the Product runtime and its pinned Git input untouched.

.EXAMPLE
.\Tools\Test-GhosttyVtReleaseArchives.ps1 -DownloadRoot .build\vt-1.0.2\downloads -RepeatDownloadRoot .build\vt-1.0.2\repeat -MinisignPath .build\tools\minisign.exe -UpstreamGitPath .build\vt-1.0.2\upstream-git -DestinationRoot .build\vt-1.0.2\stage
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$DownloadRoot,
    [Parameter(Mandatory)][string]$RepeatDownloadRoot,
    [Parameter(Mandatory)][string]$MinisignPath,
    [Parameter(Mandatory)][string]$UpstreamGitPath,
    [Parameter(Mandatory)][string]$DestinationRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
Import-Module (Join-Path $PSScriptRoot 'TerminalEngine\GhosttyReleaseArchive.psm1') -ErrorAction Stop

$record = Join-Path $repoRoot 'External\TerminalEngine\GhosttyVtReleaseCandidate.v1.json'
$release = Get-Content -LiteralPath $record -Raw | ConvertFrom-Json
if ($release.schemaVersion -ne 1) {
    throw 'Unsupported Ghostty VT release candidate record schema.'
}
$signatures = Confirm-RSGhosttyReleaseArchiveSignatures -RepoRoot $repoRoot -Release $release `
    -DownloadRoot $DownloadRoot -RepeatDownloadRoot $RepeatDownloadRoot -MinisignPath $MinisignPath
if ($signatures.ChecksumsSha256 -cne [string]$release.checksumsSha256) {
    throw 'Ghostty signed checksum manifest differs from the reviewed release record.'
}

$staged = Expand-RSGhosttyReleaseArchiveInputs -RepoRoot $repoRoot -Release $release `
    -SourceArchivePath $signatures.SourceArchive -DependencyArchivePath $signatures.DependencyArchive `
    -DestinationRoot $DestinationRoot

Confirm-RSGhosttyReleaseGitMembers -RepoRoot $repoRoot -Release $release -UpstreamGitPath $UpstreamGitPath -SourceRoot $staged.SourceRoot
$buildZon = [IO.File]::ReadAllText((Join-Path $staged.SourceRoot 'build.zig.zon'))
$appVersion = [regex]::Match($buildZon, '(?m)^\s*\.version\s*=\s*"(?<version>[^"]+)"')
if (-not $appVersion.Success -or $appVersion.Groups['version'].Value -cne [string]$release.upstreamAppVersion) {
    throw 'The Ghostty app source version differs from the verified release record.'
}
Set-RSGhosttyReleaseArchiveOverlay -RepoRoot $repoRoot -Release $release -SourceRoot $staged.SourceRoot

[pscustomobject]@{
    Tag = [string]$release.tag
    Version = $staged.Version
    UpstreamAppSourceVersion = [string]$release.upstreamAppVersion
    UpstreamTagObject = [string]$release.upstreamTagObject
    UpstreamCommit = [string]$release.upstreamCommit
    UpstreamTree = [string]$release.upstreamTree
    ChecksumsSha256 = $signatures.ChecksumsSha256
    SourceArchiveSha256 = [string]$release.source.sha256
    DependencyArchiveSha256 = [string]$release.dependencyBundle.sha256
    OmittedGitPathsSha256 = [string]$release.gitPruning.omittedPathsSha256
    SourceInventorySha256 = [string]$release.source.inventorySha256
    PatchedSourceInventorySha256 = [string]$release.overlay.inventorySha256
    DependencyInventorySha256 = [string]$release.dependencyBundle.inventorySha256
    SourceRoot = $staged.SourceRoot
    PackageRoot = $staged.PackageRoot
}
