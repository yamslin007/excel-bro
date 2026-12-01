param(
    [Parameter(Mandatory=$true)][string]$AssemblyPath,
    [ValidateSet('Excel','Wps')][string]$HostKind = 'Excel',
    [string]$UpgradeFromAssemblyPath,
    [string]$ExpectedSha256,
    [switch]$PlanUpgrade,
    # 只补齐缺失/悬空的那几项，不覆盖已有的可用注册；可在 Excel 运行时调用。
    [switch]$Ensure,
    # 只撤掉指向本文件的注册；指向别的文件的注册一律跳过。
    [switch]$Unregister
)
$ErrorActionPreference = 'Stop'
$assemblyFile = (Resolve-Path -LiteralPath $AssemblyPath).Path
if ([IO.Path]::GetFileName($assemblyFile) -ne 'ExcelBro.ReviewStrip.dll') { throw 'Unexpected component filename.' }
$assembly = [Reflection.AssemblyName]::GetAssemblyName($assemblyFile).FullName
$assemblyUri = [Uri]$assemblyFile
# .NET Framework COM activation follows RegAsm's file URI, with literal spaces.
$codebase = $assemblyUri.GetComponents([UriComponents]::AbsoluteUri, [UriFormat]::SafeUnescaped)
$types = @(
    @{Id='{18A068D2-FCA2-43DC-BD24-060F9F63E15F}'; Class='ExcelBro.NativeReview.Connect'; ProgId='ExcelBro.ReviewStrip.Connect'},
    @{Id='{47B854FD-87A4-4081-AC26-83DBCC115D76}'; Class='ExcelBro.NativeReview.StripControl'; ProgId='ExcelBro.ReviewStrip.Control'}
)
$views = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)
$hostKey = if ($HostKind -eq 'Excel') {
    'Software\Microsoft\Office\Excel\Addins\ExcelBro.ReviewStrip.Connect'
} else {
    'Software\Kingsoft\Office\ET\Addins\ExcelBro.ReviewStrip.Connect'
}
$friendlyName = 'Excel Bro comparison strip'

if ($PlanUpgrade -and !$UpgradeFromAssemblyPath) { throw 'PlanUpgrade needs the verified previous component path.' }
if ($Ensure -and $Unregister) { throw 'Choose either -Ensure or -Unregister.' }
if (($Ensure -or $Unregister) -and ($PlanUpgrade -or $UpgradeFromAssemblyPath)) { throw '-Ensure / -Unregister cannot be combined with an upgrade.' }
if ($ExpectedSha256 -and (Get-FileHash -LiteralPath $assemblyFile -Algorithm SHA256).Hash -ne $ExpectedSha256) {
    throw 'Review strip hash did not match the selected artifact.'
}

function ConvertFrom-CodeBase {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    try { return ([Uri]$Value).LocalPath } catch { return $null }
}

function Write-StripClass {
    param($BaseKey, $Type)
    $root = 'Software\Classes\CLSID\' + $Type.Id
    $key = $BaseKey.CreateSubKey($root + '\InprocServer32')
    try {
        $key.SetValue('', 'mscoree.dll'); $key.SetValue('ThreadingModel','Both');
        $key.SetValue('Class',$Type.Class); $key.SetValue('Assembly',$assembly);
        $key.SetValue('RuntimeVersion','v4.0.30319'); $key.SetValue('CodeBase',$codebase)
    } finally { $key.Dispose() }
    $key = $BaseKey.CreateSubKey('Software\Classes\' + $Type.ProgId + '\CLSID')
    try { $key.SetValue('', $Type.Id) } finally { $key.Dispose() }
    $key = $BaseKey.CreateSubKey($root + '\ProgId')
    try { $key.SetValue('', $Type.ProgId) } finally { $key.Dispose() }
}

function Write-StripHost {
    param($BaseKey)
    $key = $BaseKey.CreateSubKey($hostKey)
    try {
        $key.SetValue('FriendlyName', $friendlyName);
        $key.SetValue('Description','UI-only comparison labels and exit command');
        if ($null -eq $key.GetValue('LoadBehavior')) {
            $key.SetValue('LoadBehavior',0,[Microsoft.Win32.RegistryValueKind]::DWord)
        }
    } finally { $key.Dispose() }
}

function Get-StripGaps {
    # 逐项读回真实注册，只报告缺什么；不写任何值。
    param($BaseKey, $View)
    $gaps = @()
    $owned = $true
    $codebases = @()
    $hostEntry = $BaseKey.OpenSubKey($hostKey)
    if (!$hostEntry) { $gaps += "$($View):host-key" }
    else {
        try { if ($null -eq $hostEntry.GetValue('LoadBehavior')) { $gaps += "$($View):load-behavior" } }
        finally { $hostEntry.Dispose() }
    }
    foreach ($type in $types) {
        $key = $BaseKey.OpenSubKey('Software\Classes\CLSID\' + $type.Id + '\InprocServer32')
        if (!$key) { $gaps += "$($View):class:$($type.ProgId)"; $owned = $false; continue }
        try {
            $value = [string]$key.GetValue('CodeBase')
            $codebases += $value
            $file = ConvertFrom-CodeBase $value
            if ($key.GetValue('') -ne 'mscoree.dll' -or $key.GetValue('Class') -ne $type.Class -or
                [string]::IsNullOrWhiteSpace($value) -or ($file -and ![IO.File]::Exists($file))) {
                # 变量后紧跟 ':' 会被当成作用域限定，必须用 $(...) 括起来。
                $gaps += "$($View):class-values:$($type.ProgId)"
            }
            if ($file -and [IO.File]::Exists($file) -and
                ![string]::Equals($file, $assemblyFile, [StringComparison]::OrdinalIgnoreCase)) {
                $owned = $false
            }
        } finally { $key.Dispose() }
        $progIdKey = $BaseKey.OpenSubKey('Software\Classes\' + $type.ProgId + '\CLSID')
        if (!$progIdKey) { $gaps += "$($View):progid:$($type.ProgId)" }
        else { try { if ([string]$progIdKey.GetValue('') -ne $type.Id) { $gaps += "$($View):progid:$($type.ProgId)" } } finally { $progIdKey.Dispose() } }
    }
    return [pscustomobject]@{ Gaps = $gaps; Owned = $owned; CodeBases = $codebases }
}

if ($Unregister) {
    # 只删指向本文件的键。指向别的路径（另一份安装）时整体跳过，交给那个安装自己处理。
    $removed = @()
    $skipped = @()
    foreach ($view in $views) {
        $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        try {
            $state = Get-StripGaps -BaseKey $base -View $view
            if (!$state.Owned) { $skipped += "$($view.ToString()):owned-elsewhere"; continue }
            foreach ($type in $types) {
                try {
                    $base.DeleteSubKeyTree('Software\Classes\CLSID\' + $type.Id, $false)
                    $base.DeleteSubKeyTree('Software\Classes\' + $type.ProgId, $false)
                    $removed += "$($view.ToString()):$($type.ProgId)"
                } catch { $skipped += "$($view.ToString()):$($type.ProgId) $($_.Exception.Message)" }
            }
            try { $base.DeleteSubKeyTree($hostKey, $false); $removed += "$($view.ToString()):host-key" }
            catch { $skipped += "$($view.ToString()):host-key $($_.Exception.Message)" }
        } finally { $base.Dispose() }
    }
    [ordered]@{ Mode='unregister'; File=$assemblyFile; Removed=$removed; Skipped=$skipped } | ConvertTo-Json -Depth 4
    return
}

if ($Ensure) {
    # 补齐缺失项；可用于正在运行的宿主（只写注册表，不连接、不刷新既有进程）。
    $repaired = @()
    $kept = @()
    foreach ($view in $views) {
        $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        try {
            $state = Get-StripGaps -BaseKey $base -View $view
            if ($state.Gaps.Count -eq 0) { continue }
            # 逐类判定：只有「这一项自己指向一个真实存在的文件」才保留；
            # 缺键、值不全、CodeBase 悬空一律补写成当前文件。
            foreach ($type in $types) {
                $probe = $base.OpenSubKey('Software\Classes\CLSID\' + $type.Id + '\InprocServer32')
                $usable = $false
                if ($probe) {
                    try {
                        $file = ConvertFrom-CodeBase ([string]$probe.GetValue('CodeBase'))
                        $usable = [bool]$file -and [IO.File]::Exists($file) -and
                            [string]::Equals($file, $assemblyFile, [StringComparison]::OrdinalIgnoreCase)
                    } finally { $probe.Dispose() }
                }
                if ($usable) { $kept += "$($view.ToString()):$($type.ProgId)"; continue }
                Write-StripClass -BaseKey $base -Type $type
                $repaired += "$($view.ToString()):$($type.ProgId)"
            }
            $hostEntry = $base.OpenSubKey($hostKey)
            $hasHost = $false
            if ($hostEntry) { try { $hasHost = $null -ne $hostEntry.GetValue('LoadBehavior') } finally { $hostEntry.Dispose() } }
            if (!$hasHost) { Write-StripHost -BaseKey $base; $repaired += "$($view.ToString()):host-key" }
            $base.CreateSubKey('Software\Classes\CLSID\' + $types[1].Id + '\Control').Dispose()
            $base.CreateSubKey('Software\Classes\CLSID\' + $types[1].Id + '\Implemented Categories\{40FC6ED4-2438-11CF-A3DB-080036F12502}').Dispose()
        } finally { $base.Dispose() }
    }
    $after = @()
    foreach ($view in $views) {
        $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        try { $after += (Get-StripGaps -BaseKey $base -View $view).Gaps } finally { $base.Dispose() }
    }
    $finalState = if ($after.Count -eq 0) { if ($repaired.Count -or $kept.Count) { 'repaired' } else { 'complete' } } else { 'incomplete' }
    [ordered]@{
        Mode='ensure'; State=$finalState; File=$assemblyFile
        Repaired=$repaired; KeptExisting=$kept; RemainingGaps=$after
    } | ConvertTo-Json -Depth 4
    return
}

# An upgrade is separate from first registration: preserve Office load and
# resiliency settings and touch only the two existing class values in each view.
if ($UpgradeFromAssemblyPath) {
    if (!$ExpectedSha256) { throw 'An upgrade requires the expected SHA-256 of the selected artifact.' }
    $oldFile = (Resolve-Path -LiteralPath $UpgradeFromAssemblyPath).Path
    $oldName = [Reflection.AssemblyName]::GetAssemblyName($oldFile)
    $nextName = [Reflection.AssemblyName]::GetAssemblyName($assemblyFile)
    if ([IO.Path]::GetFileName($oldFile) -ne 'ExcelBro.ReviewStrip.dll' -or
        $oldName.Name -ne 'ExcelBro.ReviewStrip' -or $nextName.Name -ne $oldName.Name -or
        $nextName.Version -lt [Version]'1.0.0.3' -or $nextName.Version -le $oldName.Version -or
        $oldFile -eq $assemblyFile) {
        throw 'Expected a newer ReviewStrip assembly at a different, fixed path.'
    }
    $oldUri = [Uri]$oldFile
    $oldCodebases = @($oldUri.AbsoluteUri, $oldUri.GetComponents([UriComponents]::AbsoluteUri, [UriFormat]::SafeUnescaped))
    $entries = @()
    $changed = @()
    try {
        $loadBehavior = @()
        foreach ($view in $views) {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
            try {
                $hostEntry = $base.OpenSubKey($hostKey)
                if (!$hostEntry) { throw "No existing $HostKind registration in $view." }
                try {
                    $loadBehavior += [pscustomobject]@{View=$view.ToString(); Value=$hostEntry.GetValue('LoadBehavior')}
                } finally { $hostEntry.Dispose() }
                foreach ($type in $types) {
                    $root = 'Software\Classes\CLSID\' + $type.Id
                    $key = $base.OpenSubKey($root + '\InprocServer32', !$PlanUpgrade)
                    if (!$key) { throw "Missing existing review strip class $($type.Id) in $view." }
                    $oldCodebase = $key.GetValue('CodeBase')
                    $entries += [pscustomobject]@{Key=$key; Type=$type; View=$view; PreviousCodeBase=$oldCodebase}
                    if ($key.GetValue('') -ne 'mscoree.dll' -or $key.GetValue('Class') -ne $type.Class -or
                        $oldCodebase -notin $oldCodebases -or $key.GetValue('Assembly') -ne $oldName.FullName -or
                        $key.GetValueKind('CodeBase') -ne 'String' -or $key.GetValueKind('Assembly') -ne 'String') {
                        throw "The existing review strip class $($type.Id) in $view does not match the approved baseline."
                    }
                }
            } finally { $base.Dispose() }
        }
        # Excel and WPS share these COM classes, even if only one host's
        # Addins key is relevant to the caller.
        $running = @(Get-Process -Name EXCEL,et -ErrorAction SilentlyContinue | Select-Object Id,ProcessName)
        if ($PlanUpgrade) {
            [ordered]@{
                Mode='read-only'
                File=$assemblyFile
                Version=$nextName.Version.ToString()
                PreviousVersion=$oldName.Version.ToString()
                ClassesVerified=$entries.Count
                ExistingLoadBehavior=$loadBehavior
                RunningHosts=$running
                CanUpgrade=($running.Count -eq 0)
            } | ConvertTo-Json -Depth 4
            return
        }
        if ($running.Count) { throw 'Excel or WPS Table is still running. Process recovery or unsaved work before applying the upgrade.' }
        foreach ($entry in $entries) {
            $key = $entry.Key
            if ($key.GetValue('CodeBase') -ne $entry.PreviousCodeBase -or $key.GetValue('Assembly') -ne $oldName.FullName) {
                throw "The approved baseline changed in $($entry.View)."
            }
            $changed += $entry
            $key.SetValue('Assembly', $assembly, [Microsoft.Win32.RegistryValueKind]::String)
            $key.SetValue('CodeBase', $codebase, [Microsoft.Win32.RegistryValueKind]::String)
        }
        foreach ($entry in $changed) {
            if ($entry.Key.GetValue('CodeBase') -ne $codebase -or $entry.Key.GetValue('Assembly') -ne $assembly) {
                throw "Review strip upgrade readback failed in $($entry.View)."
            }
        }
        Write-Output 'Updated the existing COM classes. Verify the actual version from a new, ordinary Excel session.'
    } catch {
        $rollbackErrors = @()
        foreach ($entry in $changed) {
            try {
                if ($entry.Key.GetValue('CodeBase') -notin @($entry.PreviousCodeBase,$codebase) -or
                    $entry.Key.GetValue('Assembly') -notin @($oldName.FullName,$assembly)) {
                    throw 'The class changed outside the upgrade.'
                }
                $entry.Key.SetValue('Assembly', $oldName.FullName, [Microsoft.Win32.RegistryValueKind]::String)
                $entry.Key.SetValue('CodeBase', $entry.PreviousCodeBase, [Microsoft.Win32.RegistryValueKind]::String)
            } catch { $rollbackErrors += "$($entry.View) $($entry.Type.Id): $($_.Exception.Message)" }
        }
        if ($rollbackErrors.Count) { throw "Upgrade failed and rollback needs attention: $($rollbackErrors -join ', ')" }
        throw
    } finally {
        foreach ($entry in $entries) { $entry.Key.Dispose() }
    }
    return
}
# Per-user registration only; no RegAsm /admin, no host process restart or forced connection.
foreach ($view in $views) {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
        foreach ($type in $types) {
            $root = 'Software\Classes\CLSID\' + $type.Id
            $existing = $base.OpenSubKey($root + '\InprocServer32')
            if ($existing) {
                try { if ($existing.GetValue('CodeBase') -and $existing.GetValue('CodeBase') -notin @($codebase,$assemblyUri.AbsoluteUri)) { throw 'Another native strip installation owns this COM class; not replaced.' } }
                finally { $existing.Dispose() }
            }
            Write-StripClass -BaseKey $base -Type $type
        }
        $key = $base.CreateSubKey('Software\Classes\CLSID\' + $types[1].Id + '\Control'); $key.Dispose()
        $key = $base.CreateSubKey('Software\Classes\CLSID\' + $types[1].Id + '\Implemented Categories\{40FC6ED4-2438-11CF-A3DB-080036F12502}'); $key.Dispose()
        Write-StripHost -BaseKey $base
    } finally { $base.Dispose() }
}
Write-Output 'Registered on demand. Existing host processes were not connected or changed.'
