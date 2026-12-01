param([string]$OutputDirectory="$PSScriptRoot/build/v4")
$ErrorActionPreference = 'Stop'
$output = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Path $output -Force | Out-Null
$library = Join-Path $output 'ExcelBro.WpsRecoveryCard.xll'
& cl.exe /nologo /utf-8 /W4 /WX /O2 /LD /MT /DUNICODE /D_UNICODE "/Fo$output/RecoveryCard.obj" "/Fe$library" "$PSScriptRoot/RecoveryCard.cpp" /link /DYNAMICBASE /NXCOMPAT
if ($LASTEXITCODE -ne 0) { throw 'WPS recovery card build failed' }
$manifest = @{ filename = 'ExcelBro.WpsRecoveryCard.xll'; sha256 = (Get-FileHash -LiteralPath $library -Algorithm SHA256).Hash.ToLowerInvariant(); protocolVersion = 1; implementationVersion = 4 }
$manifest | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $output 'component.json') -Encoding utf8
