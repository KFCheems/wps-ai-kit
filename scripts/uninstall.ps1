$ErrorActionPreference = "Stop"

Get-Process -Name "wps-ai-kit" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue

$JsAddonsRoot = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
& schtasks /Delete /TN "WpsAiKit-FollowWps" /F 2>$null | Out-Null
foreach ($ver in @("WpsAiKit_3.0.0", "WpsAiKit_2.3.0", "WpsAiKit_2.2.0", "WpsAiKit_2.1.0", "WpsAiKit_2.0.0", "WpsAiKit_1.0.0")) {
    $Dest = Join-Path $JsAddonsRoot $ver
    if (Test-Path $Dest) {
        Remove-Item -Recurse -Force $Dest
    }
}

$PublishXml = Join-Path $JsAddonsRoot "publish.xml"
if (Test-Path $PublishXml) {
    try {
        [xml]$doc = Get-Content $PublishXml -Raw
        if ($null -ne $doc.DocumentElement) {
            $nodes = @($doc.DocumentElement.SelectNodes("jsplugin[@name='WpsAiKit']"))
            foreach ($n in $nodes) { [void]$doc.DocumentElement.RemoveChild($n) }
            $doc.Save($PublishXml)
        }
    } catch {}
}

Write-Host "[OK] WPS AI Kit uninstalled." -ForegroundColor Green
