# Compatibility bootstrap for the pinned DxUi installer. It prepares the complete vcpkg checkout
# consumed during the restore. ASCII only; parses in Windows PowerShell 5.1.
Set-StrictMode -Version Latest

function Assert-VcpkgCheckoutPlainPath([string] $Path) {
    $full = [IO.Path]::GetFullPath($Path)
    for ($cursor = $full; $cursor; $cursor = [IO.Path]::GetDirectoryName($cursor)) {
        try { $attributes = [IO.File]::GetAttributes($cursor) }
        catch [IO.FileNotFoundException] { continue }
        catch [IO.DirectoryNotFoundException] { continue }
        if ($attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Reparse path refused: $cursor" }
    }
    return $full
}

function Select-VcpkgCheckoutCommit([string] $Root, [string] $Commit) {
    if (-not (& git.exe -C $Root rev-parse --verify --quiet "$Commit^{commit}")) {
        & git.exe -C $Root fetch origin $Commit
        if ($LASTEXITCODE -ne 0) { throw "Unable to fetch pinned vcpkg commit $Commit." }
    }
    & git.exe -C $Root checkout --detach --quiet $Commit
    if ($LASTEXITCODE -ne 0) { throw "Unable to check out pinned vcpkg commit $Commit." }
}

function Publish-VcpkgSourceCheckout([string] $Root, [string] $Repository, [string] $Commit) {
    $parent = Split-Path -Parent $Root
    [void][IO.Directory]::CreateDirectory($parent)
    $stage = Assert-VcpkgCheckoutPlainPath (Join-Path $parent ('~v' + [guid]::NewGuid().ToString('N').Substring(0,12)))
    [void](New-Item -ItemType Directory -Path $stage -ErrorAction Stop)
    try {
        & git.exe -c core.longpaths=true clone -c core.longpaths=true --no-checkout $Repository $stage
        if ($LASTEXITCODE -ne 0) { throw "git clone failed with exit code $LASTEXITCODE." }
        Select-VcpkgCheckoutCommit $stage $Commit
        $head = & git.exe -C $stage rev-parse HEAD
        if ($LASTEXITCODE -ne 0 -or $head -cne $Commit) { throw 'The staged vcpkg checkout has the wrong commit.' }
        $dirty = & git.exe -C $stage --no-optional-locks status --porcelain
        if ($LASTEXITCODE -ne 0 -or $dirty) { throw 'The staged vcpkg checkout could not be verified clean.' }
        for ($attempt = 1; ; $attempt++) {
            try {
                [IO.Directory]::Move((Assert-VcpkgCheckoutPlainPath $stage), (Assert-VcpkgCheckoutPlainPath $Root))
                $stage = $null
                break
            } catch [IO.IOException] {
                if ($attempt -ge 10 -or ($_.Exception.GetBaseException().HResult -band 0xffff) -notin @(32, 33)) { throw }
                Start-Sleep -Milliseconds 100
            }
        }
    } finally {
        if ($stage -and (Test-Path -LiteralPath $stage)) {
            try { Remove-Item -LiteralPath (Assert-VcpkgCheckoutPlainPath $stage) -Recurse -Force -ErrorAction Stop }
            catch { Write-Warning "Could not remove the failed vcpkg stage '$stage': $($_.Exception.Message)" }
        }
    }
}

function Initialize-VcpkgToolCheckout {
    <#
    .SYNOPSIS
    Makes ToolRoot a complete, clean vcpkg checkout at the commit a vcpkg-tool.json names.
    .DESCRIPTION
    A DxUi installer pinned before 2026-11-19 clones vcpkg with --filter=blob:none unless <OutputRoot>\vcpkg-tool
    already is a clean checkout of the repository and commit its vcpkg-tool.json names, which it then reuses. vcpkg
    extracts each versioned port with git read-tree and checkout-index in an environment that holds only
    GIT_INDEX_FILE. Without SystemRoot that Git resolves no host, so a blob a partial clone left on the server fails
    the restore with "Could not resolve host: github.com". Call this with that installer's <OutputRoot>\vcpkg-tool
    before running it: it clones completely, or completes an earlier partial clone in place, and checks out the
    pinned commit. A fresh clone is staged, verified and published by rename. A failed
    attempt cleans up its own stage and preserves an existing checkout.
    .PARAMETER ToolIdentityPath
    The vcpkg-tool.json that names the vcpkg repository URL and full commit.
    .PARAMETER ToolRoot
    The managed vcpkg checkout directory, for example <OutputRoot>\vcpkg-tool.
    .OUTPUTS
    None. Git progress goes to the host; failures throw.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ToolIdentityPath, [Parameter(Mandatory)][string]$ToolRoot)
    $identity = Get-Content -Raw -LiteralPath $ToolIdentityPath | ConvertFrom-Json
    $repository = [string]$identity.repository
    $commit = ([string]$identity.commit).ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($repository) -or $commit -notmatch '^[0-9a-f]{40}$') {
        throw "$ToolIdentityPath must contain a repository URL and a full 40-character commit hash."
    }
    $root = Assert-VcpkgCheckoutPlainPath $ToolRoot
    $gitDirectory = Assert-VcpkgCheckoutPlainPath (Join-Path $root '.git')
    if (-not [IO.Directory]::Exists($gitDirectory)) {
        if (Test-Path -LiteralPath $root) { throw "The managed vcpkg path exists but is not a Git checkout: $root" }
        Write-Host "Cloning the complete vcpkg checkout into $root" -ForegroundColor Cyan
        Publish-VcpkgSourceCheckout $root $repository $commit
        $global:LASTEXITCODE = 0
        return
    } else {
        $origin = & git.exe -C $root remote get-url origin
        if ($LASTEXITCODE -ne 0 -or ([string]$origin).TrimEnd('/') -ne $repository.TrimEnd('/')) {
            throw "The managed vcpkg checkout does not use the pinned repository: $repository"
        }
        # The filter setting goes only once every object is local, so an interrupted completion is retried.
        if (& git.exe -C $root config --get remote.origin.partialclonefilter) {
            Write-Host "Completing the partial vcpkg clone in $root" -ForegroundColor Cyan
            if ((& git.exe -C $root rev-parse --is-shallow-repository) -eq 'true') {
                & git.exe -C $root fetch --unshallow origin
                if ($LASTEXITCODE -ne 0) { throw "Unable to unshallow the managed vcpkg checkout (exit code $LASTEXITCODE)." }
            }
            & git.exe -C $root fetch --refetch --no-filter origin
            if ($LASTEXITCODE -ne 0) { throw "Unable to complete the managed vcpkg checkout (exit code $LASTEXITCODE)." }
            & git.exe -C $root config --unset-all remote.origin.partialclonefilter
            & git.exe -C $root config --unset-all remote.origin.promisor
        }
    }
    if ((& git.exe -C $root rev-parse --verify --quiet HEAD) -ne $commit) {
        # The default branch normally holds the pinned commit; fetch it, with its history, only when it is missing.
        Select-VcpkgCheckoutCommit $root $commit
    }
    $global:LASTEXITCODE = 0
}

Export-ModuleMember -Function Initialize-VcpkgToolCheckout
