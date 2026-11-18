param([Parameter(Mandatory=$true)][string]$AssemblyPath, [ValidateSet('Excel','Wps')][string]$HostKind = 'Excel', [string]$UpgradeFromAssemblyPath)
$ErrorActionPreference = 'Stop'
$assemblyFile = (Resolve-Path -LiteralPath $AssemblyPath).Path
if ([IO.Path]::GetFileName($assemblyFile) -ne 'ExcelBro.ReviewStrip.dll') { throw 'Unexpected component filename.' }
$assembly = [Reflection.AssemblyName]::GetAssemblyName($assemblyFile).FullName
$codebase = ([Uri]$assemblyFile).AbsoluteUri
$upgradeCodebase = $null
if ($UpgradeFromAssemblyPath) {
    $oldFile = (Resolve-Path -LiteralPath $UpgradeFromAssemblyPath).Path
    $oldName = [Reflection.AssemblyName]::GetAssemblyName($oldFile)
    if ([IO.Path]::GetFileName($oldFile) -ne 'ExcelBro.ReviewStrip.dll' -or $oldName.Name -ne 'ExcelBro.ReviewStrip') { throw 'Unexpected previous component.' }
    $upgradeCodebase = ([Uri]$oldFile).AbsoluteUri
}
$types = @(
    @{Id='{18A068D2-FCA2-43DC-BD24-060F9F63E15F}'; Class='ExcelBro.NativeReview.Connect'; ProgId='ExcelBro.ReviewStrip.Connect'},
    @{Id='{47B854FD-87A4-4081-AC26-83DBCC115D76}'; Class='ExcelBro.NativeReview.StripControl'; ProgId='ExcelBro.ReviewStrip.Control'}
)
# Per-user registration only; no RegAsm /admin, no host process restart or forced connection.
foreach ($view in @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)) {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
        foreach ($type in $types) {
            $root = 'Software\Classes\CLSID\' + $type.Id
            $existing = $base.OpenSubKey($root + '\InprocServer32')
            if ($existing) {
                try { if ($existing.GetValue('CodeBase') -and $existing.GetValue('CodeBase') -ne $codebase -and $existing.GetValue('CodeBase') -ne $upgradeCodebase) { throw 'Another native strip installation owns this COM class; not replaced.' } }
                finally { $existing.Dispose() }
            }
            $key = $base.CreateSubKey($root + '\InprocServer32')
            try {
                $key.SetValue('', 'mscoree.dll'); $key.SetValue('ThreadingModel','Both');
                $key.SetValue('Class',$type.Class); $key.SetValue('Assembly',$assembly);
                $key.SetValue('RuntimeVersion','v4.0.30319'); $key.SetValue('CodeBase',$codebase)
            } finally { $key.Dispose() }
            $key = $base.CreateSubKey('Software\Classes\' + $type.ProgId + '\CLSID')
            try { $key.SetValue('', $type.Id) } finally { $key.Dispose() }
            $key = $base.CreateSubKey($root + '\ProgId')
            try { $key.SetValue('', $type.ProgId) } finally { $key.Dispose() }
        }
        $key = $base.CreateSubKey('Software\Classes\CLSID\' + $types[1].Id + '\Control'); $key.Dispose()
        $key = $base.CreateSubKey('Software\Classes\CLSID\' + $types[1].Id + '\Implemented Categories\{40FC6ED4-2438-11CF-A3DB-080036F12502}'); $key.Dispose()
        $hostKey = if ($HostKind -eq 'Excel') { 'Software\Microsoft\Office\Excel\Addins\ExcelBro.ReviewStrip.Connect' } else { 'Software\Kingsoft\Office\ET\Addins\ExcelBro.ReviewStrip.Connect' }
        $key = $base.CreateSubKey($hostKey)
        try {
            $key.SetValue('FriendlyName','Excel Bro comparison strip');
            $key.SetValue('Description','UI-only comparison labels and exit command');
            $key.SetValue('LoadBehavior',0,[Microsoft.Win32.RegistryValueKind]::DWord)
        } finally { $key.Dispose() }
    } finally { $base.Dispose() }
}
Write-Output 'Registered on demand. Existing host processes were not connected or changed.'
