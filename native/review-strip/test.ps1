param([string]$OutputDirectory = "$PSScriptRoot/../../outputs/native-review-strip-build", [string]$EvidenceDirectory = "$PSScriptRoot/../../outputs/a1-native-run-20261114-dualview-strip/evidence")
$ErrorActionPreference = 'Stop'
& "$PSScriptRoot/build.ps1" -OutputDirectory $OutputDirectory
$compiler = [IO.Path]::GetFullPath((Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'))
$dll = [IO.Path]::GetFullPath((Join-Path $OutputDirectory 'ExcelBro.ReviewStrip.dll'))
$executable = [IO.Path]::GetFullPath((Join-Path $OutputDirectory 'ControlTests.exe'))
$source = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot 'ControlTests.cs'))
$officeInterop = [IO.Path]::GetFullPath((Join-Path $env:WINDIR 'assembly/GAC_MSIL/office/15.0.0.0__71e9bce111e9429c/office.dll'))
& $compiler /nologo /target:exe "/out:$executable" "/reference:$dll" "/reference:$officeInterop" /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /reference:System.Core.dll $source
if ($LASTEXITCODE -ne 0) { throw 'Native control test compilation failed.' }
New-Item -ItemType Directory -Path $EvidenceDirectory -Force | Out-Null
& $executable (Join-Path $EvidenceDirectory 'native-right-control.png') (Join-Path $EvidenceDirectory 'native-left-control.png')
if ($LASTEXITCODE -ne 0) { throw 'Native control tests failed.' }
