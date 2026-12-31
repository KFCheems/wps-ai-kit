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
$EscExe = $ExePath.Replace("\", "\\")
$TokenJs = "window.WPS_AI_TOKEN = `"$Token`";`nwindow.WPS_AI_EXE = `"$EscExe`";`n"
[System.IO.File]::WriteAllText((Join-Path $AddinSrc "js\token.js"), $TokenJs, [System.Text.Encoding]::ASCII)

$JsAddonsRoot = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
New-Item -ItemType Directory -Force -Path $JsAddonsRoot | Out-Null

# Clean legacy folders if present
foreach ($old in @("WpsAiKit_1.0.0", "WpsAiKit_2.0.0", "WpsAiKit_2.1.0", "WpsAiKit_2.2.0", "WpsAiKit_2.3.0")) {
    $OldDest = Join-Path $JsAddonsRoot $old
    if (Test-Path $OldDest) {
        Remove-Item -Recurse -Force $OldDest
    }
}

$AddinName = "WpsAiKit"
$AddinVer = "3.0.0"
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

# Register zero-RAM Event-Driven Follow-WPS Task (Event ID 4688) when elevated
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) {
    try {
        & auditpol /set /subcategory:"{0cce922b-69ae-11d9-bed3-505054503030}" /success:enable | Out-Null
        $wpsPaths = @()
        foreach ($r in @("C:\Program Files (x86)\Kingsoft\WPS Office", "C:\Program Files\Kingsoft\WPS Office", ($env:LOCALAPPDATA + "\Kingsoft\WPS Office"))) {
            if (Test-Path $r) {
                Get-ChildItem -Path $r -Recurse -Include "wps.exe","et.exe","wpp.exe" -File -ErrorAction SilentlyContinue | ForEach-Object {
                    $wpsPaths += $_.FullName
                }
            }
        }
        $wpsPaths = $wpsPaths | Select-Object -Unique
        if ($wpsPaths.Count -gt 0) {
            $userSid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
            $conds = ($wpsPaths | ForEach-Object { "Data='" + $_.Replace("'", "&apos;") + "'" }) -join " or "
            $xpath = "*[System[(EventID=4688)] and EventData[Data[@Name='NewProcessName'] and ($conds)]]"
            $taskXml = @"
<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <Triggers>
    <EventTrigger>
      <Enabled>true</Enabled>
      <Subscription>&lt;QueryList&gt;&lt;Query Id="0" Path="Security"&gt;&lt;Select Path="Security"&gt;$xpath&lt;/Select&gt;&lt;/Query&gt;&lt;/QueryList&gt;</Subscription>
    </EventTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>$userSid</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <ExecutionTimeLimit>PT0S</ExecutionTimeLimit>
    <Enabled>true</Enabled>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>$ExePath</Command>
      <Arguments>--follow-wps</Arguments>
      <WorkingDirectory>$Root</WorkingDirectory>
    </Exec>
  </Actions>
</Task>
"@
            $tmpXml = Join-Path $env:TEMP "WpsAiKit-FollowWps.xml"
            [System.IO.File]::WriteAllText($tmpXml, $taskXml, [System.Text.Encoding]::Unicode)
            & schtasks /Create /TN "WpsAiKit-FollowWps" /XML $tmpXml /F | Out-Null
            $rc = $LASTEXITCODE
            Remove-Item -Force $tmpXml -ErrorAction SilentlyContinue
            if ($rc -eq 0) {
                Write-Host "[OK] Registered zero-RAM Follow-WPS trigger (Event 4688 -> $($wpsPaths.Count) WPS binaries)" -ForegroundColor Green
            } else {
                Write-Host "[WARN] schtasks returned exit code $rc" -ForegroundColor Yellow
            }
        }
    } catch {
        Write-Host "[WARN] Could not register Follow-WPS trigger: $_" -ForegroundColor Yellow
    }
}

# Start service only if WPS is currently running (otherwise zero-idle!)
Get-Process -Name "wps-ai-kit" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 300
$wpsNow = Get-Process -Name "wps","et","wpp" -ErrorAction SilentlyContinue
if ($wpsNow) {
    Start-Process -FilePath $ExePath -ArgumentList "--follow-wps" -WorkingDirectory $Root
} else {
    Write-Host "[OK] Addin v2.3.0 installed. WPS is not running; backend will auto-start when WPS opens." -ForegroundColor Green
    exit 0
}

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
