param(
    [string]$OutputDirectory,
    [string]$WorkDirectory,
    [string]$PythonPath = "python",
    [ValidatePattern('^\d+\.\d+\.\d+(?:[-.][A-Za-z0-9]+)*$')][string]$Version
)

$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $PSScriptRoot
$workDir = if ($WorkDirectory) { [IO.Path]::GetFullPath($WorkDirectory) } else {
    Join-Path $projectRoot (".tmp\installer-" + [Guid]::NewGuid().ToString("N"))
}
$appStageDir = Join-Path $workDir "app"
$pyInstallerDir = Join-Path $workDir "pyinstaller"
$outputDir = if ($OutputDirectory) { [IO.Path]::GetFullPath($OutputDirectory) } else {
    Join-Path $projectRoot "dist"
}
$package = Get-Content -Raw -LiteralPath (Join-Path $projectRoot "package.json") |
    ConvertFrom-Json
$appVersion = if ($Version) { $Version } else { [string]$package.version }
$installerName = "Excel-Bro-Setup-$appVersion.exe"
$installerPath = Join-Path $outputDir $installerName
$manifestPath = Join-Path $projectRoot "apps\excel-addin\manifest.xml"
$iconPath = Join-Path $PSScriptRoot "excel-bro.ico"
if (-not (Test-Path -LiteralPath $iconPath -PathType Leaf)) {
    throw "安装包图标文件不存在：$iconPath"
}

$manifestText = [IO.File]::ReadAllText(
    $manifestPath,
    [Text.UTF8Encoding]::new($false)
)
[xml]$manifest = $manifestText
$manifestVersion = [Version]$manifest.OfficeApp.Version
if ($manifestVersion -lt [Version]"1.0.0.0") {
    throw "Office 加载项 manifest 版本不能低于 1.0.0.0：$manifestVersion"
}
if (
    [string]::IsNullOrWhiteSpace($manifest.OfficeApp.IconUrl.DefaultValue) -or
    [string]::IsNullOrWhiteSpace(
        $manifest.OfficeApp.HighResolutionIconUrl.DefaultValue
    )
) {
    throw "Office 加载项 manifest 必须包含 IconUrl 和 HighResolutionIconUrl。"
}

function Find-InnoSetupCompiler {
    $configured = $env:INNO_SETUP_COMPILER
    if (-not [string]::IsNullOrWhiteSpace($configured)) {
        $configuredPath = [IO.Path]::GetFullPath($configured)
        if (-not (Test-Path -LiteralPath $configuredPath -PathType Leaf)) {
            throw "INNO_SETUP_COMPILER 指向的文件不存在：$configuredPath"
        }
        return $configuredPath
    }

    $command = Get-Command "ISCC.exe" -ErrorAction SilentlyContinue
    if ($null -ne $command) {
        return $command.Source
    }

    $candidates = @(
        (Join-Path ${env:ProgramFiles(x86)} "Inno Setup 7\ISCC.exe"),
        (Join-Path $env:ProgramFiles "Inno Setup 7\ISCC.exe"),
        (Join-Path ${env:ProgramFiles(x86)} "Inno Setup 6\ISCC.exe"),
        (Join-Path $env:ProgramFiles "Inno Setup 6\ISCC.exe"),
        (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 7\ISCC.exe"),
        (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 6\ISCC.exe")
    )
    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return $candidate
        }
    }

    throw (
        "未找到 Inno Setup 命令行编译器 ISCC.exe。请安装 Inno Setup 7，" +
        "或设置 INNO_SETUP_COMPILER 指向 ISCC.exe。"
    )
}

function Assert-ExitCode {
    param([string]$Step)
    if ($LASTEXITCODE -ne 0) { throw "$Step failed (exit $LASTEXITCODE)." }
}

function Enable-NativeCompiler {
    if ($env:VSCMD_ARG_TGT_ARCH -in @("x64", "amd64") -and $env:INCLUDE -and $env:LIB -and
        (Get-Command cl.exe -ErrorAction SilentlyContinue)) { return }
    $vswhere = Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"
    if (-not (Test-Path -LiteralPath $vswhere -PathType Leaf)) {
        throw "WPS modules require the Visual Studio x64 C++ build tools (cl.exe)."
    }
    $installation = & $vswhere -latest -products '*' `
        -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
    Assert-ExitCode "Find Visual Studio C++ tools"
    if (-not $installation) { throw "Visual Studio x64 C++ build tools not found." }
    & (Join-Path $installation "Common7\Tools\Launch-VsDevShell.ps1") `
        -Arch amd64 -HostArch amd64 -SkipAutomaticLocation
    Get-Command cl.exe -ErrorAction Stop | Out-Null
    if (-not $env:INCLUDE -or -not $env:LIB) {
        throw "Visual Studio x64 C++ and Windows SDK include/library paths are not configured."
    }
}

if (Test-Path -LiteralPath $workDir) { throw "Choose a new staging directory: $workDir" }
if (Test-Path -LiteralPath $installerPath) { throw "The requested installer already exists: $installerPath" }
New-Item -ItemType Directory -Force -Path $appStageDir | Out-Null
New-Item -ItemType Directory -Force -Path $outputDir | Out-Null

$iscc = Find-InnoSetupCompiler
$nativeStageDir = Join-Path $workDir "native"
$reviewStageDir = Join-Path $nativeStageDir "review"
$wpsStripStageDir = Join-Path $nativeStageDir "wps-strip"
$wpsCardStageDir = Join-Path $nativeStageDir "wps-card"
Enable-NativeCompiler
& (Join-Path $projectRoot "native\review-strip\build.ps1") -OutputDirectory $reviewStageDir
& (Join-Path $projectRoot "native\wps-review-strip\build.ps1") -OutputDirectory $wpsStripStageDir
& (Join-Path $projectRoot "native\wps-recovery-card\build.ps1") -OutputDirectory $wpsCardStageDir

Push-Location $projectRoot
try {
    npm.cmd run build:addin
    Assert-ExitCode "Excel production build"
    npm.cmd run build:wps
    Assert-ExitCode "WPS production build"
    & $PythonPath -m PyInstaller `
        --noconfirm `
        --clean `
        --onedir `
        --noconsole `
        --icon $iconPath `
        --name ExcelBro `
        --distpath (Join-Path $pyInstallerDir "dist") `
        --workpath (Join-Path $pyInstallerDir "work") `
        --specpath (Join-Path $pyInstallerDir "spec") `
        --paths $projectRoot `
        --add-data "$projectRoot\config\capabilities.json;config" `
        --add-data "$wpsStripStageDir\ExcelBro.WpsReviewStrip.xll;native/wps-review-strip/build" `
        --add-data "$wpsStripStageDir\component.json;native/wps-review-strip/build" `
        --add-data "$wpsCardStageDir\ExcelBro.WpsRecoveryCard.xll;native/wps-recovery-card/build/v4" `
        --add-data "$wpsCardStageDir\component.json;native/wps-recovery-card/build/v4" `
        --collect-all claude_agent_sdk `
        --collect-submodules uvicorn `
        --hidden-import tkinter `
        --hidden-import tkinter.filedialog `
        --exclude-module cv2 `
        --exclude-module IPython `
        --exclude-module matplotlib `
        --exclude-module numba `
        --exclude-module pyarrow `
        --exclude-module PyQt5 `
        --exclude-module pytest `
        --exclude-module scipy `
        --exclude-module torch `
        --exclude-module yt_dlp `
        (Join-Path $PSScriptRoot "runtime.py")
    Assert-ExitCode "Freeze Windows runtime"
} finally {
    Pop-Location
}

Copy-Item `
    -Path (Join-Path $pyInstallerDir "dist\ExcelBro\*") `
    -Destination $appStageDir `
    -Recurse `
    -Force

$frontendDir = Join-Path $appStageDir "frontend"
$wpsFrontendDir = Join-Path $appStageDir "wps-frontend"
$catalogDir = Join-Path $appStageDir "catalog"
New-Item -ItemType Directory -Force -Path $frontendDir | Out-Null
New-Item -ItemType Directory -Force -Path $wpsFrontendDir | Out-Null
New-Item -ItemType Directory -Force -Path $catalogDir | Out-Null
Copy-Item `
    -Path (Join-Path $projectRoot "apps\excel-addin\dist\*") `
    -Destination $frontendDir `
    -Recurse `
    -Force
Copy-Item `
    -Path (Join-Path $projectRoot "apps\wps-addin\dist\*") `
    -Destination $wpsFrontendDir `
    -Recurse `
    -Force

Copy-Item -LiteralPath $manifestPath -Destination $appStageDir
Copy-Item -LiteralPath $manifestPath -Destination $catalogDir
Copy-Item `
    -LiteralPath (Join-Path $PSScriptRoot "install_tasks.ps1") `
    -Destination $appStageDir `
    -Force

# 原生对比条必须随安装包交付：宿主按当前用户登记发现它，没有这份文件就只能
# 走「未加载原生对比栏」的备用路径。目录带版本号，升级时新旧版本可并存，
# 登记由 install_tasks.ps1 在安装末尾按安装目录内的实际版本写入。
$nativeDll = Join-Path $reviewStageDir "ExcelBro.ReviewStrip.dll"
if (-not (Test-Path -LiteralPath $nativeDll -PathType Leaf)) {
    throw "原生对比条构建失败：$nativeDll"
}
$nativeVersion = [Reflection.AssemblyName]::GetAssemblyName(
    $nativeDll
).Version.ToString()
$nativeInstallDir = Join-Path $appStageDir "Native\ReviewStrip\$nativeVersion"
New-Item -ItemType Directory -Force -Path $nativeInstallDir | Out-Null
Copy-Item -LiteralPath $nativeDll -Destination $nativeInstallDir -Force
$nativeScriptDir = Join-Path $appStageDir "native\review-strip"
New-Item -ItemType Directory -Force -Path $nativeScriptDir | Out-Null
Copy-Item `
    -LiteralPath (Join-Path $projectRoot "native\review-strip\register.ps1") `
    -Destination $nativeScriptDir `
    -Force

# Python modules are frozen by import analysis. Verify the physical payload
# before passing it to Inno Setup.
$forbidden = Get-ChildItem -LiteralPath $appStageDir -Recurse -Force -File | Where-Object {
    $_.Name -match '^(\.env($|\.)|model-connections\.json$|localhost\.)' -or
    $_.Extension -match '^\.(key|pfx|db|sqlite3?|xlsx?|xlsm|xlsb)$'
}
if ($forbidden) {
    throw "Unexpected private or development files in stage: $($forbidden.Name -join ', ')"
}

$selfTestPath = Join-Path $workDir "frozen-self-test.json"
$exe = Join-Path $appStageDir "ExcelBro.exe"
$selfTest = Start-Process -FilePath $exe -ArgumentList "--self-test", "`"$selfTestPath`"" `
    -WorkingDirectory $appStageDir -WindowStyle Hidden -Wait -PassThru
if ($selfTest.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $selfTestPath -PathType Leaf)) {
    throw "The staged runtime failed its self-test (exit $($selfTest.ExitCode))."
}

$innoScript = Join-Path $PSScriptRoot "excel_bro.iss"
& $iscc `
    "/DSourceDir=$appStageDir" `
    "/DOutputDir=$outputDir" `
    "/DAppVersion=$appVersion" `
    $innoScript
if ($LASTEXITCODE -ne 0) {
    throw "Inno Setup 构建失败，退出代码：$LASTEXITCODE"
}
if (-not (Test-Path -LiteralPath $installerPath -PathType Leaf)) {
    throw "安装包生成失败：$installerPath"
}

(Get-FileHash -LiteralPath $installerPath -Algorithm SHA256).Hash.ToLowerInvariant() + "  " + $installerName |
    Set-Content -LiteralPath "$installerPath.sha256" -Encoding ascii
Get-Item -LiteralPath $installerPath
