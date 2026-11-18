param([Parameter(Mandatory=$true)][string]$OutputPath)
$ErrorActionPreference = 'Stop'
# Activate the inert component only. Does not create/attach Office applications.
$type = [Type]::GetTypeFromProgID('ExcelBro.ReviewStrip.Connect', $true)
$component = [Activator]::CreateInstance($type)
try {
    $version = $component.ProtocolVersion
    if ($version -ne 1) { throw 'Unexpected native component version.' }
    [ordered]@{protocolVersion=$version; activation='passed'; hostAttached=$component.FactoryReady; windowsCreated=0; utc=[DateTime]::UtcNow.ToString('o')} |
        ConvertTo-Json | Set-Content -LiteralPath $OutputPath -Encoding utf8
} finally { if ([Runtime.InteropServices.Marshal]::IsComObject($component)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($component) } }
