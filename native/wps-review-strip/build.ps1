param([string]$OutputDirectory="$PSScriptRoot/../../outputs/wps-instance-loader-20261115/ui-build")
$ErrorActionPreference='Stop'
$compiler=(Get-Command cl.exe -ErrorAction Stop).Source
$output=[IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Path $output -Force | Out-Null
& $compiler /nologo /utf-8 /W4 /WX /O2 /LD /MT /DUNICODE /D_UNICODE "/Fo$output/InstanceStrip.obj" "/Fe$output/ExcelBro.WpsReviewStrip.xll" "$PSScriptRoot/InstanceStrip.cpp" /link /DYNAMICBASE /NXCOMPAT
if($LASTEXITCODE -ne 0){throw 'WPS instance strip build failed'}
$hash=[Security.Cryptography.SHA256]::Create()
try{$digest=[BitConverter]::ToString($hash.ComputeHash([IO.File]::ReadAllBytes("$output/ExcelBro.WpsReviewStrip.xll"))).Replace('-','').ToLowerInvariant()}finally{$hash.Dispose()}
$manifest=@{filename='ExcelBro.WpsReviewStrip.xll';sha256=$digest;protocolVersion=1;implementationVersion=65542}
[IO.File]::WriteAllText("$output/component.json",($manifest|ConvertTo-Json),(New-Object Text.UTF8Encoding($false)))
$digest
