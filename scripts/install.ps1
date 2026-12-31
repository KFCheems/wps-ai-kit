$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$AddinSrc = Join-Path $Root "addin"
$ExePath = Join-Path $Root "wps-ai-kit.exe"
$CfgPath = Join-Path $Root "config.json"
$CfgExample = Join-Path $Root "config.example.json"
$TokenTxt = Join-Path $Root "token.txt"

if (!(Test-Path $ExePath)) {
    Write-Host "[ERROR] wps-ai-kit.exe not found in $Root" -ForegroundColor Red
    exit 1
}

if (!(Test-Path $CfgPath) -and (Test-Path $CfgExample)) {
    Copy-Item $CfgExample $CfgPath
}

if (!(Test-Path $TokenTxt)) {
    $bytes = New-Object byte[] 24
    [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($bytes)
    $tok = ($bytes | ForEach-Object { $_.ToString("x2") }) -join ""
    [System.IO.File]::WriteAllText($TokenTxt, "$tok`n", [System.Text.Encoding]::ASCII)
}
$Token = (Get-Content $TokenTxt -Raw).Trim()
$TokenJs = "window.WPS_AI_TOKEN = `"$Token`";`n"
[System.IO.File]::WriteAllText((Join-Path $AddinSrc "js\token.js"), $TokenJs, [System.Text.Encoding]::ASCII)

$JsAddonsRoot = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
New-Item -ItemType Directory -Force -Path $JsAddonsRoot | Out-Null

# Clean legacy folders if present
foreach ($old in @("WpsAiKit_1.0.0", "WpsAiKit_2.0.0", "WpsAiKit_2.1.0")) {
    $OldDest = Join-Path $JsAddonsRoot $old
    if (Test-Path $OldDest) {
        Remove-Item -Recurse -Force $OldDest
    }
}

$AddinName = "WpsAiKit"
$AddinVer = "2.2.0"
$Dest = Join-Path $JsAddonsRoot "${AddinName}_${AddinVer}"
if (Test-Path $Dest) {
    Remove-Item -Recurse -Force $Dest
}
Copy-Item -Recurse -Force $AddinSrc $Dest

$PublishXml = Join-Path $JsAddonsRoot "publish.xml"
[xml]$doc = $null
if (Test-Path $PublishXml) {
    try { [xml]$doc = Get-Content $PublishXml -Raw } catch { $doc = $null }
}
if ($null -eq $doc -or $null -eq $doc.DocumentElement -or $doc.DocumentElement.Name -ne "jsplugins") {
    [xml]$doc = "<jsplugins></jsplugins>"
}

$rootNode = $doc.DocumentElement
$existing = @($rootNode.SelectNodes("jsplugin[@name='$AddinName']"))
foreach ($node in $existing) {
    [void]$rootNode.RemoveChild($node)
}

foreach ($t in @("wps", "et", "wpp")) {
    $el = $doc.CreateElement("jsplugin")
    $el.SetAttribute("name", $AddinName)
    $el.SetAttribute("type", $t)
    $el.SetAttribute("url", $Dest)
    $el.SetAttribute("version", $AddinVer)
    [void]$rootNode.AppendChild($el)
}
$doc.Save($PublishXml)

# Restart service cleanly in background (zero console window, native tray icon)
Get-Process -Name "wps-ai-kit" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 300
Start-Process -FilePath $ExePath -WorkingDirectory $Root

$scheme = "http"
$healthUrl = "${scheme}://127.0.0.1:18080/health"
$ok = $false
for ($i = 0; $i -lt 15; $i++) {
    Start-Sleep -Milliseconds 300
    try {
        $raw = & curl.exe -s --noproxy "*" --max-time 2 $healthUrl 2>$null
        if ($raw) {
            $res = $raw | ConvertFrom-Json
            if ($res.ok) {
                Write-Host "[OK] WPS AI Kit v$($res.version) installed & running (OCR: $($res.ocrEngine), PID: $($res.pid))" -ForegroundColor Green
                $ok = $true
                break
            }
        }
    } catch {}
}
if (-not $ok) {
    Write-Host "[WARN] Addin installed to $Dest, but health check timed out." -ForegroundColor Yellow
}
