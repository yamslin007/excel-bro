param([string]$OutputDirectory = "$PSScriptRoot/../../outputs/native-review-strip-build")
$ErrorActionPreference = 'Stop'
$compiler = [IO.Path]::GetFullPath((Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'))
$officeInterop = [IO.Path]::GetFullPath((Join-Path $env:WINDIR 'assembly/GAC_MSIL/office/15.0.0.0__71e9bce111e9429c/office.dll'))
$source = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot 'ReviewStrip.cs'))
$viewportSource = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot 'ViewportStrip.cs'))
if (!(Test-Path -LiteralPath $compiler) -or !(Test-Path -LiteralPath $officeInterop)) {
    throw 'Native strip build requires .NET Framework 4 compiler and Office 15 primary interop assembly.'
}
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$dll = Join-Path ([IO.Path]::GetFullPath($OutputDirectory)) 'ExcelBro.ReviewStrip.dll'
& $compiler /nologo /target:library /platform:anycpu /optimize+ "/out:$dll" "/link:$officeInterop" /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /reference:Microsoft.CSharp.dll $source $viewportSource
if ($LASTEXITCODE -ne 0) { throw 'Native strip compilation failed.' }
Get-FileHash -LiteralPath $dll | Select-Object Path,Hash
