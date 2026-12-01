param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("Install", "Uninstall")]
    [string]$Action,

    [Parameter(Mandatory = $true)]
    [string]$InstallDir
)

$ErrorActionPreference = "Stop"

$shareName = "ExcelBroAddins"
$certificateSubject = "CN=Excel Bro localhost"
$manifestName = "manifest.xml"
$executableName = "ExcelBro.exe"

function ConvertTo-PowerShellLiteral {
    param([Parameter(Mandatory = $true)][string]$Value)

    return "'" + $Value.Replace("'", "''") + "'"
}

function Read-Utf8Text {
    param([Parameter(Mandatory = $true)][string]$Path)

    return [IO.File]::ReadAllText(
        $Path,
        [Text.UTF8Encoding]::new($false)
    )
}

function Get-ManifestIdentity {
    param([Parameter(Mandatory = $true)][string]$ManifestPath)

    [xml]$manifestXml = Read-Utf8Text -Path $ManifestPath
    $idText = [string]$manifestXml.OfficeApp.Id
    $versionText = [string]$manifestXml.OfficeApp.Version
    if ([string]::IsNullOrWhiteSpace($idText) -or [string]::IsNullOrWhiteSpace($versionText)) {
        throw "加载项清单缺少 Id 或 Version：$ManifestPath"
    }
    return [pscustomobject]@{
        Id      = [guid]$idText
        IdText  = $idText
        Version = $versionText
    }
}

function Write-InstallTaskLog {
    param(
        [Parameter(Mandatory = $true)][string]$LogPath,
        [Parameter(Mandatory = $true)][string]$Message
    )

    try {
        $timestamp = [DateTimeOffset]::Now.ToString("yyyy-MM-dd HH:mm:ss.fff zzz")
        [IO.File]::AppendAllText(
            $LogPath,
            "$timestamp  $Message$([Environment]::NewLine)",
            [Text.UTF8Encoding]::new($false)
        )
    }
    catch {
        # Logging must never mask the real install/uninstall outcome.
    }
}

function Resolve-ValidatedInstallDir {
    param([Parameter(Mandatory = $true)][string]$Candidate)

    $resolved = [IO.Path]::GetFullPath($Candidate)
    $root = [IO.Path]::GetPathRoot($resolved)
    if ([string]::IsNullOrWhiteSpace($root)) {
        throw "安装目录必须是绝对路径：$resolved"
    }
    if ($resolved.TrimEnd(
        [IO.Path]::DirectorySeparatorChar,
        [IO.Path]::AltDirectorySeparatorChar
    ).Equals(
        $root.TrimEnd(
            [IO.Path]::DirectorySeparatorChar,
            [IO.Path]::AltDirectorySeparatorChar
        ),
        [StringComparison]::OrdinalIgnoreCase
    )) {
        throw "不能把 Excel Bro 直接安装到磁盘根目录：$resolved"
    }
    return $resolved
}

function Stop-ExcelBroRuntime {
    Get-Process -Name "ExcelBro" -ErrorAction SilentlyContinue |
        Stop-Process -Force

    for ($attempt = 0; $attempt -lt 20; $attempt += 1) {
        $remaining = Get-Process `
            -Name "ExcelBro" `
            -ErrorAction SilentlyContinue
        if ($null -eq $remaining) {
            return
        }
        Start-Sleep -Milliseconds 250
    }
    throw "Excel Bro 本地服务未能停止，请关闭后重试。"
}

function Remove-LegacyInstall {
    param([Parameter(Mandatory = $true)][string]$CurrentInstallDir)

    $legacyDir = [IO.Path]::GetFullPath(
        (Join-Path $env:LOCALAPPDATA "Programs\Excel Bro")
    )
    if ($legacyDir.Equals(
        $CurrentInstallDir,
        [StringComparison]::OrdinalIgnoreCase
    )) {
        return
    }

    $legacyExecutable = Join-Path $legacyDir $executableName
    $legacyManifest = Join-Path $legacyDir $manifestName
    $legacyUninstaller = Join-Path $legacyDir "uninstall.ps1"
    if (
        (Test-Path -LiteralPath $legacyExecutable -PathType Leaf) -and
        (Test-Path -LiteralPath $legacyManifest -PathType Leaf) -and
        (Test-Path -LiteralPath $legacyUninstaller -PathType Leaf)
    ) {
        Remove-Item -LiteralPath $legacyDir -Recurse -Force
    }
}

function Invoke-ElevatedShareAction {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet("Install", "Uninstall")]
        [string]$ShareAction,

        [Parameter(Mandatory = $true)]
        [string]$CatalogDir
    )

    $principal = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    $shareLiteral = ConvertTo-PowerShellLiteral $shareName
    $catalogLiteral = ConvertTo-PowerShellLiteral $CatalogDir
    $principalLiteral = ConvertTo-PowerShellLiteral $principal

    if ($ShareAction -eq "Install") {
        $operation = @"
`$existing = Get-SmbShare -Name $shareLiteral -ErrorAction SilentlyContinue
if (`$null -ne `$existing) {
    Remove-SmbShare -Name $shareLiteral -Force -Confirm:`$false
}
New-SmbShare -Name $shareLiteral -Path $catalogLiteral -ReadAccess $principalLiteral |
    Out-Null
Get-NetFirewallRule -Direction Inbound |
    Where-Object { `$_.DisplayName -match 'SMB-In' } |
    Enable-NetFirewallRule -ErrorAction SilentlyContinue
"@
    }
    else {
        $operation = @"
`$existing = Get-SmbShare -Name $shareLiteral -ErrorAction SilentlyContinue
if (`$null -ne `$existing) {
    `$actualPath = [IO.Path]::GetFullPath(`$existing.Path)
    `$expectedPath = [IO.Path]::GetFullPath($catalogLiteral)
    if (-not `$actualPath.Equals(
        `$expectedPath,
        [StringComparison]::OrdinalIgnoreCase
    )) {
        throw "共享路径与当前安装目录不一致，拒绝删除：`$actualPath"
    }
    Remove-SmbShare -Name $shareLiteral -Force -Confirm:`$false
}
"@
    }

    $elevatedScript = @"
`$ErrorActionPreference = "Stop"
$operation
"@
    $encoded = [Convert]::ToBase64String(
        [Text.Encoding]::Unicode.GetBytes($elevatedScript)
    )

    try {
        $process = Start-Process `
            -FilePath "powershell.exe" `
            -Verb RunAs `
            -WindowStyle Hidden `
            -ArgumentList "-NoProfile", "-EncodedCommand", $encoded `
            -PassThru `
            -Wait
    }
    catch {
        throw "管理员授权已取消，无法$(
            if ($ShareAction -eq "Install") { "创建" } else { "移除" }
        ) Excel 本机加载项目录。"
    }

    if ($process.ExitCode -ne 0) {
        throw "Excel 本机加载项目录操作失败，退出代码：$($process.ExitCode)。"
    }
}

$certificateForegroundHelper = @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class ExcelBroForeground {
    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc cb, IntPtr p);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Auto)] private static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern bool AttachThreadInput(uint a, uint b, bool f);
    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] private static extern bool BringWindowToTop(IntPtr h);
    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
    private delegate bool EnumWindowsProc(IntPtr h, IntPtr p);
    private const int SW_SHOW = 5;
    public static bool BringDialogToFront(uint targetPid) {
        IntPtr target = IntPtr.Zero;
        EnumWindows(delegate(IntPtr h, IntPtr p) {
            uint pid;
            GetWindowThreadProcessId(h, out pid);
            if (pid != targetPid) return true;
            if (!IsWindowVisible(h)) return true;
            StringBuilder sb = new StringBuilder(64);
            GetClassName(h, sb, sb.Capacity);
            if (sb.ToString() == "#32770") { target = h; return false; }
            return true;
        }, IntPtr.Zero);
        if (target == IntPtr.Zero) return false;
        uint dummy;
        uint fgThread = GetWindowThreadProcessId(GetForegroundWindow(), out dummy);
        uint thisThread = GetCurrentThreadId();
        AttachThreadInput(thisThread, fgThread, true);
        ShowWindow(target, SW_SHOW);
        BringWindowToTop(target);
        SetForegroundWindow(target);
        AttachThreadInput(thisThread, fgThread, false);
        return true;
    }
}
'@

function New-LocalhostCertificate {
    param(
        [Parameter(Mandatory = $true)][string]$Directory,
        [Parameter(Mandatory = $true)][string]$Executable
    )

    if ((Test-Path -LiteralPath $Directory) -and
        ((Get-Item -LiteralPath $Directory -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw "证书目录不能是重解析点：$Directory"
    }
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User
    $acl = [Security.AccessControl.DirectorySecurity]::new()
    $acl.SetAccessRuleProtection($true, $false)
    $rule = [Security.AccessControl.FileSystemAccessRule]::new(
        $sid, "FullControl", "ContainerInherit,ObjectInherit", "None", "Allow"
    )
    $acl.AddAccessRule($rule)
    $directoryInfo = [IO.DirectoryInfo]::new($Directory)
    if ($PSVersionTable.PSEdition -eq "Core") {
        if ($directoryInfo.Exists) {
            [IO.FileSystemAclExtensions]::SetAccessControl($directoryInfo, $acl)
        } else {
            [IO.FileSystemAclExtensions]::Create($directoryInfo, $acl)
        }
    } elseif ($directoryInfo.Exists) {
        $directoryInfo.SetAccessControl($acl)
    } else {
        $directoryInfo.Create($acl)
    }

    $generator = Start-Process -FilePath $Executable `
        -ArgumentList "--create-localhost-certificate" `
        -WindowStyle Hidden -Wait -PassThru
    if ($generator.ExitCode -ne 0) {
        throw "本机 localhost 证书生成失败，退出代码：$($generator.ExitCode)"
    }
    foreach ($name in ("localhost.cer", "localhost.crt", "localhost.key")) {
        if (-not (Test-Path -LiteralPath (Join-Path $Directory $name) -PathType Leaf)) {
            throw "本机 localhost 证书文件缺失：$name"
        }
    }
    # A same-volume move can retain ACLs from the generation directory.
    $keyAcl = [Security.AccessControl.FileSecurity]::new()
    $keyAcl.SetAccessRuleProtection($true, $false)
    $keyAcl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new(
        $sid, "FullControl", "Allow"
    ))
    $keyInfo = [IO.FileInfo]::new((Join-Path $Directory "localhost.key"))
    if ($PSVersionTable.PSEdition -eq "Core") {
        [IO.FileSystemAclExtensions]::SetAccessControl($keyInfo, $keyAcl)
    } else {
        $keyInfo.SetAccessControl($keyAcl)
    }
}

function Install-RootCertificate {
    param([Parameter(Mandatory = $true)][string]$CertificatePath)

    $certificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new(
        $CertificatePath
    )

    if (-not ("ExcelBroForeground" -as [type])) {
        Add-Type -TypeDefinition $certificateForegroundHelper
    }

    # $store.Add() 会弹出系统的证书信任"安全警告"对话框。因为本进程
    # 由安装器以隐藏窗口方式启动，该对话框默认会被压在安装向导后面。
    # 把 Add 放到后台 runspace 执行，主线程轮询把对话框强制拉到前台。
    $powerShell = [PowerShell]::Create()
    $powerShell.AddScript({
        param($StorePath, $Subject, $Thumbprint)
        $ErrorActionPreference = "Stop"
        $cert = [Security.Cryptography.X509Certificates.X509Certificate2]::new(
            $StorePath
        )
        $rootStore = [Security.Cryptography.X509Certificates.X509Store]::new(
            "Root",
            [Security.Cryptography.X509Certificates.StoreLocation]::CurrentUser
        )
        $rootStore.Open(
            [Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite
        )
        try {
            $rootStore.Add($cert)
            if (-not ($rootStore.Certificates | Where-Object Thumbprint -eq $Thumbprint)) {
                throw "当前用户的 localhost 证书未获得信任。"
            }
            foreach ($existing in @($rootStore.Certificates)) {
                if (
                    $existing.Subject -eq $Subject -and
                    $existing.Thumbprint -ne $Thumbprint
                ) {
                    $rootStore.Remove($existing)
                }
            }
        }
        finally {
            $rootStore.Close()
        }
    }).AddArgument($CertificatePath).AddArgument(
        $certificateSubject
    ).AddArgument($certificate.Thumbprint) | Out-Null

    $currentPid = [System.Diagnostics.Process]::GetCurrentProcess().Id
    $async = $powerShell.BeginInvoke()
    try {
        while (-not $async.IsCompleted) {
            [ExcelBroForeground]::BringDialogToFront($currentPid) | Out-Null
            Start-Sleep -Milliseconds 150
        }
        $powerShell.EndInvoke($async)
    }
    finally {
        $powerShell.Dispose()
    }
}

function Remove-RootCertificates {
    $store = [Security.Cryptography.X509Certificates.X509Store]::new(
        "Root",
        [Security.Cryptography.X509Certificates.StoreLocation]::CurrentUser
    )
    $store.Open(
        [Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite
    )
    try {
        foreach ($certificate in @($store.Certificates)) {
            if ($certificate.Subject -eq $certificateSubject) {
                $store.Remove($certificate)
            }
        }
    }
    finally {
        $store.Close()
    }
}

function Start-ExcelBroRuntime {
    param(
        [Parameter(Mandatory = $true)][string]$Executable,
        [Parameter(Mandatory = $true)][string]$WorkingDirectory
    )

    $runtimeProcess = Start-Process `
        -FilePath $Executable `
        -WorkingDirectory $WorkingDirectory `
        -WindowStyle Hidden `
        -PassThru

    for ($attempt = 0; $attempt -lt 40; $attempt += 1) {
        Start-Sleep -Milliseconds 500
        if ($runtimeProcess.HasExited) {
            throw "Excel Bro 本地服务启动后异常退出。"
        }
        $healthy = $false
        try {
            $response = Invoke-WebRequest `
                -UseBasicParsing `
                -Uri "http://127.0.0.1:8765/health" `
                -TimeoutSec 1
            if ($response.StatusCode -eq 200) {
                $healthy = $true
            }
        }
        catch {
            continue
        }
        if ($healthy) {
            $listener = Get-NetTCPConnection `
                -LocalPort 8765 `
                -State Listen `
                -ErrorAction SilentlyContinue
            if ($null -ne $listener -and
                $listener.OwningProcess -eq $runtimeProcess.Id) {
                return
            }
            throw "健康检查对应的进程不是当前安装目录中的 Excel Bro。"
        }
    }
    throw "Excel Bro 本地服务未能启动。"
}

function Register-ExcelBroAddin {
    param([Parameter(Mandatory = $true)][string]$ManifestPath)

    $manifest = Get-ManifestIdentity -ManifestPath $ManifestPath
    $manifestId = $manifest.IdText
    $manifestVersion = $manifest.Version

    $storeId = "\\$env:COMPUTERNAME\$shareName"
    $storeIdJson = $storeId.Replace("\", "\\")

    $wefRoot = Join-Path $env:LOCALAPPDATA "Microsoft\Office\16.0\WEF"
    $filesystemExcelDir = Join-Path $wefRoot "AddinInfo\1\filesystem\Excel"
    $addinDir = Join-Path $filesystemExcelDir "1\${manifestId}_${manifestVersion}"
    New-Item -ItemType Directory -Force -Path $addinDir | Out-Null

    $bootJson = (
        '{"solid":"' + $manifestId +
        '","storeid":"' + $storeIdJson +
        '","appversion":"' + $manifestVersion +
        '","equivalentaddins":[]}'
    )
    [IO.File]::WriteAllText(
        (Join-Path $addinDir "boot.json"),
        $bootJson,
        [Text.UTF8Encoding]::new($false)
    )

    $metaPath = Join-Path $filesystemExcelDir "meta.json"
    $unixNow = [int64][DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $metaJson = '{"minorversion":1,"lastupdate":' + $unixNow + '}'
    [IO.File]::WriteAllText(
        $metaPath,
        $metaJson,
        [Text.UTF8Encoding]::new($false)
    )

    # 功能区（AppCommands）只有在加载项被「添加」到受信任目录后才会生成。
    # 「添加」状态记录在 Providers\<hash>\AppStates\<id>_<version>，其中
    # <hash> = base64(MD5(UTF-16LE(目录 URL)))，'/' 替换为 '_'。
    $providerHash = [Convert]::ToBase64String(
        [Security.Cryptography.MD5]::Create().ComputeHash(
            [Text.Encoding]::Unicode.GetBytes($storeId)
        )
    ).Replace('/', '_')

    $providerKey = (
        "HKCU:\Software\Microsoft\Office\16.0\WEF\Providers\" + $providerHash
    )
    if (-not (Test-Path $providerKey)) {
        New-Item -Path $providerKey -Force | Out-Null
    }
    New-ItemProperty `
        -Path $providerKey `
        -Name "UniqueId" `
        -Value $storeId `
        -PropertyType String `
        -Force | Out-Null

    New-ItemProperty `
        -Path $providerKey `
        -Name "Entitlements" `
        -Value ([DateTime]::UtcNow.ToFileTime()) `
        -PropertyType QWord `
        -Force | Out-Null

    $appStatesKey = Join-Path $providerKey "AppStates"
    if (-not (Test-Path $appStatesKey)) {
        New-Item -Path $appStatesKey -Force | Out-Null
    }
    New-ItemProperty `
        -Path $appStatesKey `
        -Name "${manifestId}_${manifestVersion}" `
        -Value ([DateTime]::UtcNow.ToFileTime()) `
        -PropertyType QWord `
        -Force | Out-Null
}

function Get-WefProviderHash {
    param([Parameter(Mandatory = $true)][string]$UniqueId)

    return [Convert]::ToBase64String(
        [Security.Cryptography.MD5]::Create().ComputeHash(
            [Text.Encoding]::Unicode.GetBytes($UniqueId)
        )
    ).Replace('/', '_')
}

# 原生对比条是 COM 加载项：宿主只在启动时按当前用户的登记列出它，登记不全就
# 静默少一项（面板随后只能走「未加载原生对比栏」的备用路径）。安装必须把组件
# 和登记一起交付，卸载必须撤掉指向本目录的登记 —— 两件事都只走 register.ps1。
function Get-ReviewStripComponent {
    param([Parameter(Mandatory = $true)][string]$InstallDir)

    $root = Join-Path $InstallDir "Native\ReviewStrip"
    if (-not (Test-Path -LiteralPath $root -PathType Container)) {
        return $null
    }
    $candidates = @(
        Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue |
            Sort-Object -Property @{ Expression = { [Version]$_.Name } } -Descending
    )
    foreach ($candidate in $candidates) {
        $dll = Join-Path $candidate.FullName "ExcelBro.ReviewStrip.dll"
        if (Test-Path -LiteralPath $dll -PathType Leaf) {
            return $dll
        }
    }
    return $null
}

function Invoke-ReviewStripRegistration {
    param(
        [Parameter(Mandatory = $true)][string]$InstallDir,
        [Parameter(Mandatory = $true)][ValidateSet("Ensure", "Unregister")][string]$Mode
    )

    $component = Get-ReviewStripComponent -InstallDir $InstallDir
    $script = Join-Path $InstallDir "native\review-strip\register.ps1"
    if (-not $component) {
        throw "安装文件不完整：缺少原生对比条组件 ExcelBro.ReviewStrip.dll"
    }
    if (-not (Test-Path -LiteralPath $script -PathType Leaf)) {
        throw "安装文件不完整：缺少原生对比条登记脚本 register.ps1"
    }

    $arguments = @(
        "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "`"$script`"",
        "-AssemblyPath", "`"$component`"", "-HostKind", "Excel"
    )
    if ($Mode -eq "Unregister") {
        $arguments += "-Unregister"
    }
    else {
        $arguments += "-Ensure"
    }
    $output = & "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" @arguments 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "原生对比条登记失败（$Mode），退出代码：$LASTEXITCODE。$($output -join ' ')"
    }
    if ($Mode -eq "Ensure" -and ($output -join "`n") -notmatch '"State":\s*"(complete|repaired)"') {
        throw "原生对比条登记未完成：$($output -join ' ')"
    }
}

function Invoke-WpsRegistration {
    param(
        [Parameter(Mandatory = $true)][string]$Executable,
        [Parameter(Mandatory = $true)][ValidateSet("Register", "Unregister")][string]$Mode
    )
    $command = if ($Mode -eq "Register") { "--register-wps" } else { "--unregister-wps" }
    # The runtime journals only this install's WPS entry. Uninstall restores the
    # previous entry only while the current entry still belongs to this install.
    $process = Start-Process -FilePath $Executable `
        -ArgumentList @($command, ('"' + $env:USERPROFILE + '"')) `
        -WindowStyle Hidden -Wait -PassThru
    if ($process.ExitCode -ne 0) {
        throw "WPS 加载项登记未完成（$Mode），退出代码：$($process.ExitCode)。原有登记未被强制覆盖。"
    }
}

function Remove-DeveloperFunctionCache {
    param([string]$CacheRoot, [guid]$ManifestId)

    # Excel retains a separate installation record for each source of the same
    # add-in. The old Registry record survives removing the sideload value.
    $records = Join-Path $CacheRoot "v*\Registry\*\$ManifestId\properties.json"
    foreach ($file in Get-ChildItem -Path $records -File -ErrorAction SilentlyContinue) {
        $dir = $file.Directory
        # A redirected cache must never turn this into cleanup outside WEF.
        $parent = $dir
        while ($parent -and -not ($parent.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            if ($parent.FullName -eq $CacheRoot) { break }
            $parent = $parent.Parent
        }
        if (-not $parent -or $parent.FullName -ne $CacheRoot -or
            ($parent.Attributes -band [IO.FileAttributes]::ReparsePoint)) { continue }
        try {
            $rawJson = [IO.File]::ReadAllText(
                $file.FullName,
                [Text.UTF8Encoding]::new($false)
            )
            $fields = (($rawJson | ConvertFrom-Json).addinid -split '\|')
        } catch { continue }
        if ($fields.Count -lt 5 -or $fields[1] -ne $ManifestId.ToString() -or
            $fields[3] -ne '5' -or $fields[4] -ne 'developer') { continue }
        foreach ($name in 'metadata.json.link', 'javascript.js.link', 'properties.json') {
            $item = Join-Path $dir.FullName $name
            if ([IO.File]::Exists($item)) { [IO.File]::Delete($item) }
        }
        if (-not (Get-ChildItem -LiteralPath $dir.FullName -Force)) { [IO.Directory]::Delete($dir.FullName) }
    }
}

function Remove-StaleWefState {
    param([guid]$ManifestId)
    $wefRoot = "HKCU:\Software\Microsoft\Office\16.0\WEF"
    $cacheRoot = Join-Path `
        $env:LOCALAPPDATA `
        "Microsoft\Office\16.0\WEF\{96F651A8-A028-49B0-BA44-B9088B0ACC78}"

    $developerKey = Join-Path $wefRoot "Developer"
    if ((Test-Path $developerKey) -and
        (Get-Item -LiteralPath $developerKey).GetValueNames() -contains $ManifestId.ToString()) {
        Remove-ItemProperty -LiteralPath $developerKey -Name $ManifestId.ToString()
    }
    Remove-DeveloperFunctionCache -CacheRoot (Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\WEF\CustomFunctions') -ManifestId $ManifestId

    $legacyProviders = @('developer', "\\localhost\$shareName", "\\127.0.0.1\$shareName")
    $providersRoot = Join-Path $wefRoot "Providers"
    if (Test-Path $providersRoot) {
        foreach ($provider in Get-ChildItem $providersRoot) {
            $uniqueId = (Get-ItemProperty `
                -Path $provider.PSPath `
                -Name "UniqueId" `
                -ErrorAction SilentlyContinue).UniqueId
            if ($uniqueId -notin $legacyProviders) { continue }
            $states = Join-Path $provider.PSPath 'AppStates'
            if (Test-Path -LiteralPath $states) {
                foreach ($name in (Get-Item -LiteralPath $states).GetValueNames()) {
                    if ($name -like "${ManifestId}_*") {
                        Remove-ItemProperty -LiteralPath $states -Name $name
                    }
                }
            }

            $hash = Get-WefProviderHash $uniqueId
            $cacheDir = Join-Path $cacheRoot $hash
            if ((Test-Path -LiteralPath $cacheDir) -and
                -not ((Get-Item -LiteralPath $cacheDir).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
                foreach ($folder in Get-ChildItem -LiteralPath $cacheDir -Directory -Attributes !ReparsePoint) {
                    foreach ($entry in Get-ChildItem -LiteralPath $folder.FullName -File -Filter "${ManifestId}_*") {
                        [IO.File]::Delete($entry.FullName)
                    }
                }
            }
        }
    }
}

$resolvedInstallDir = Resolve-ValidatedInstallDir $InstallDir
$catalogDir = Join-Path $resolvedInstallDir "catalog"
$manifestPath = Join-Path $catalogDir $manifestName
$executablePath = Join-Path $resolvedInstallDir $executableName
$certificateDirectory = Join-Path $resolvedInstallDir "tls"
$certificatePath = Join-Path $certificateDirectory "localhost.cer"
$installLogPath = Join-Path $resolvedInstallDir "install-tasks.log"

if ($Action -eq "Install") {
    try {
        [IO.File]::WriteAllText($installLogPath, "", [Text.UTF8Encoding]::new($false))
    }
    catch {
        # Best-effort reset of previous install log.
    }

    $currentStep = "validate-files"
    $shareCreated = $false
    $reviewStripEnsured = $false
    $wpsRegistered = $false
    $certInstalled = $false
    try {
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        foreach ($requiredPath in (
            $manifestPath,
            $executablePath
        )) {
            if (-not (Test-Path -LiteralPath $requiredPath)) {
                throw "安装文件不完整：$requiredPath"
            }
        }

        $currentStep = "parse-manifest"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        $manifestId = (Get-ManifestIdentity -ManifestPath $manifestPath).Id

        $currentStep = "stop-runtime"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Stop-ExcelBroRuntime

        $currentStep = "create-smb-share"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Invoke-ElevatedShareAction -ShareAction Install -CatalogDir $catalogDir
        $shareCreated = $true

        $currentStep = "clean-stale-wef"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Remove-StaleWefState -ManifestId $manifestId

        $currentStep = "register-excel-addin"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Register-ExcelBroAddin $manifestPath

        $currentStep = "ensure-review-strip"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Invoke-ReviewStripRegistration -InstallDir $resolvedInstallDir -Mode Ensure
        $reviewStripEnsured = $true

        $currentStep = "register-wps"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Invoke-WpsRegistration -Executable $executablePath -Mode Register
        $wpsRegistered = $true

        $currentStep = "generate-localhost-cert"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        New-LocalhostCertificate -Directory $certificateDirectory -Executable $executablePath

        $currentStep = "trust-localhost-cert"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Install-RootCertificate $certificatePath
        $certInstalled = $true

        $currentStep = "remove-legacy-install"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Remove-LegacyInstall $resolvedInstallDir

        $currentStep = "start-runtime"
        Write-InstallTaskLog -LogPath $installLogPath -Message "STEP $currentStep"
        Start-ExcelBroRuntime `
            -Executable $executablePath `
            -WorkingDirectory $resolvedInstallDir

        Write-InstallTaskLog -LogPath $installLogPath -Message "OK install-complete"
    }
    catch {
        $reason = ($_.Exception.Message -replace "[\r\n]+", " ").Trim()
        Write-InstallTaskLog -LogPath $installLogPath -Message "ERROR [$currentStep] $reason"
        Stop-ExcelBroRuntime -ErrorAction SilentlyContinue
        if ($wpsRegistered) {
            try {
                Invoke-WpsRegistration -Executable $executablePath -Mode Unregister
            }
            catch {
                # Preserve the original installation error and the WPS journal.
            }
        }
        if ($certInstalled) {
            try {
                Remove-RootCertificates
            }
            catch {
                # Preserve the original installation error.
            }
        }
        if ($reviewStripEnsured) {
            try {
                Invoke-ReviewStripRegistration -InstallDir $resolvedInstallDir -Mode Unregister
            }
            catch {
                # Preserve the original installation error.
            }
        }
        if ($shareCreated) {
            try {
                Invoke-ElevatedShareAction `
                    -ShareAction Uninstall `
                    -CatalogDir $catalogDir
            }
            catch {
                # Preserve the original installation error.
            }
        }
        throw
    }
}
else {
    try {
        Stop-ExcelBroRuntime
        Invoke-WpsRegistration -Executable $executablePath -Mode Unregister
        Invoke-ElevatedShareAction `
            -ShareAction Uninstall `
            -CatalogDir $catalogDir
        Invoke-ReviewStripRegistration -InstallDir $resolvedInstallDir -Mode Unregister
        Remove-RootCertificates
        Remove-LegacyInstall $resolvedInstallDir
        if ([IO.File]::Exists($installLogPath)) {
            [IO.File]::Delete($installLogPath)
        }
    }
    catch {
        if (Test-Path -LiteralPath $executablePath) {
            Start-Process `
                -FilePath $executablePath `
                -WorkingDirectory $resolvedInstallDir `
                -WindowStyle Hidden `
                -ErrorAction SilentlyContinue
        }
        throw
    }
}
