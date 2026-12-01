param(
    # Assembly version declared in ReviewStrip.cs, e.g. 1.0.0.4.
    [Parameter(Mandatory=$true)][string]$Version,
    # Build first (default), or reuse the existing build output.
    [switch]$SkipBuild,
    # Read-only: report what would change, write nothing.
    [switch]$PlanOnly
)
# Keep this file ASCII-only: Windows PowerShell 5.1 reads UTF-8 without BOM as ANSI.
$ErrorActionPreference = 'Stop'

# Staged per version: a rebuild must never move a DLL that the host already loaded.
$stageRoot = Join-Path $env:LOCALAPPDATA 'Programs\Excel Bro\Native\ReviewStrip'
$buildRoot = Join-Path $PSScriptRoot '../../outputs/native-review-strip-build'
$sourceVersion = (Select-String -LiteralPath (Join-Path $PSScriptRoot 'ReviewStrip.cs') `
    -Pattern 'AssemblyVersion\("([0-9.]+)"\)').Matches.Groups[1].Value
if ($sourceVersion -ne $Version) {
    throw "ReviewStrip.cs declares $sourceVersion; bump the source before upgrading to $Version."
}

if (!$SkipBuild) {
    & pwsh -NoProfile -File (Join-Path $PSScriptRoot 'build.ps1') -OutputDirectory $buildRoot | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'Native strip build failed.' }
}
$built = Join-Path $buildRoot 'ExcelBro.ReviewStrip.dll'
if (!(Test-Path -LiteralPath $built)) { throw "No built assembly at $built." }
$builtVersion = [Reflection.AssemblyName]::GetAssemblyName($built).Version.ToString()
if ($builtVersion -ne $Version) { throw "Built assembly is $builtVersion, expected $Version." }

$staged = Join-Path $stageRoot $Version
$stagedDll = Join-Path $staged 'ExcelBro.ReviewStrip.dll'
$hash = (Get-FileHash -LiteralPath $built -Algorithm SHA256).Hash

# The previous component is whatever the 64-bit class currently points at.
$previousDll = $null
foreach ($view in 'Registry64', 'Registry32') {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
    try {
        $key = $base.OpenSubKey('Software\Classes\CLSID\{18A068D2-FCA2-43DC-BD24-060F9F63E15F}\InprocServer32')
        if (!$key) { throw "No review strip class in $view; register the component first." }
        try { $codeBase = [string]$key.GetValue('CodeBase') } finally { $key.Dispose() }
    } finally { $base.Dispose() }
    try { $path = ([Uri]$codeBase).LocalPath } catch { throw "Unreadable CodeBase in $view : $codeBase" }
    if (!$previousDll) { $previousDll = $path }
}
if (!$previousDll -or !(Test-Path -LiteralPath $previousDll)) { throw "Previous component not found: $previousDll" }

# csc output is not byte-stable (MVID/timestamp), so a rebuild of the SAME source
# never matches the installed DLL by hash. Source fingerprints are the real
# "is the installed component built from this source" question -- and a mismatch
# means the version was not bumped for a behaviour change, which must not be
# silently accepted (that is exactly how a host keeps running old code).
$sourceHashes = (@('ReviewStrip.cs', 'ViewportStrip.cs') | ForEach-Object {
    "$_=" + (Get-FileHash -LiteralPath (Join-Path $PSScriptRoot $_) -Algorithm SHA256).Hash
}) -join ';'
$manifest = Join-Path $staged 'source.sha256'
$recorded = if (Test-Path -LiteralPath $manifest) { (Get-Content -LiteralPath $manifest -Raw).Trim() } else { $null }

if ($previousDll -eq $stagedDll) {
    if ($recorded -eq $sourceHashes) {
        "Already registered: $stagedDll ($hash)"
        return
    }
    if ($recorded) {
        throw "Version $Version is already installed, but these sources differ from the ones it was built from. Bump AssemblyVersion in ReviewStrip.cs and upgrade to that version; a rebuilt binary never overwrites a registered one."
    }
    # First run against a component staged by hand: record the baseline instead of
    # lying about which source produced it.
    "Already registered: $stagedDll ($hash)"
    if ($PlanOnly) {
        "Plan only: would record the source fingerprint at $manifest"
        return
    }
    Set-Content -LiteralPath $manifest -Value $sourceHashes -NoNewline -Encoding ascii
    "Recorded the source fingerprint for $Version so a rebuild without a version bump is refused."
    return
}

$running = @(Get-Process -Name EXCEL, et -ErrorAction SilentlyContinue | Select-Object Id, ProcessName)
if ($running.Count -and !$PlanOnly) {
    throw "Excel or WPS Table is running (id $($running.Id -join ',')). Close it first: a COM component cannot be swapped under a live host."
}

if (!$PlanOnly) {
    New-Item -ItemType Directory -Path $staged -Force | Out-Null
    Copy-Item -LiteralPath $built -Destination $stagedDll -Force
    $stagedHash = (Get-FileHash -LiteralPath $stagedDll -Algorithm SHA256).Hash
    if ($stagedHash -ne $hash) { throw 'Staged copy does not match the built assembly.' }
    Set-Content -LiteralPath $manifest -Value $sourceHashes -NoNewline -Encoding ascii
}

$register = Join-Path $PSScriptRoot 'register.ps1'
$arguments = @{
    AssemblyPath = $stagedDll
    UpgradeFromAssemblyPath = $previousDll
    ExpectedSha256 = $hash
}
if ($PlanOnly) { $arguments.PlanUpgrade = $true }
& pwsh -NoProfile -File $register @arguments
if ($LASTEXITCODE -ne 0) { throw 'Review strip registration failed.' }
if ($PlanOnly) { return }

foreach ($view in 'Registry64', 'Registry32') {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
    try {
        foreach ($id in '{18A068D2-FCA2-43DC-BD24-060F9F63E15F}', '{47B854FD-87A4-4081-AC26-83DBCC115D76}') {
            $key = $base.OpenSubKey("Software\Classes\CLSID\$id\InprocServer32")
            if (!$key) { throw "Missing class $id in $view after the upgrade." }
            try {
                $assembly = [string]$key.GetValue('Assembly')
                $codeBase = [string]$key.GetValue('CodeBase')
            } finally { $key.Dispose() }
            if ($assembly -notlike "*Version=$Version,*" -or ([Uri]$codeBase).LocalPath -ne $stagedDll) {
                throw "Readback mismatch in $view for $id : $assembly / $codeBase"
            }
        }
    } finally { $base.Dispose() }
}
"Upgraded to $Version ($hash). Restart Excel and reopen the task pane; the old process keeps the previous assembly."
