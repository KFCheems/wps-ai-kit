use serde_json::{json, Value};
use std::process::{Command, Stdio};

#[cfg(windows)]
use std::os::windows::process::CommandExt;

#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

fn hidden_ps(script: &str) -> Result<String, String> {
    let mut cmd = Command::new("powershell.exe");
    #[cfg(windows)]
    {
        cmd.creation_flags(CREATE_NO_WINDOW);
    }
    let out = cmd
        .args(["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script])
        .stdin(Stdio::null())
        .output()
        .map_err(|e| format!("执行 PowerShell 失败: {}", e))?;
    let stdout = String::from_utf8_lossy(&out.stdout).trim().to_string();
    let stderr = String::from_utf8_lossy(&out.stderr).trim().to_string();
    if !out.status.success() && stdout.is_empty() {
        return Err(if stderr.is_empty() {
            format!("exit {}", out.status)
        } else {
            stderr
        });
    }
    Ok(stdout)
}

/// Quietly stop non-essential WPS online/cloud/ad helper processes (never kills wps/et/wpp editors).
pub fn kill_wps_bloat_processes() -> usize {
    let targets = [
        "wpscloudsvr.exe",
        "wpscenter.exe",
        "wpsnotify.exe",
        "wpsupdate.exe",
    ];
    let mut killed = 0usize;
    for name in targets {
        let mut cmd = Command::new("taskkill");
        #[cfg(windows)]
        {
            cmd.creation_flags(CREATE_NO_WINDOW);
        }
        if let Ok(st) = cmd
            .args(["/IM", name, "/F"])
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .status()
        {
            if st.success() {
                killed += 1;
            }
        }
    }
    killed
}

pub fn get_purify_status() -> Value {
    let ps = r#"
$ErrorActionPreference = 'SilentlyContinue'
$common = Get-ItemProperty 'HKCU:\Software\Kingsoft\Office\6.0\common'
$flogin = Get-ItemProperty 'HKCU:\Software\Kingsoft\Office\6.0\plugins\officespace\flogin'
$fw = @(Get-NetFirewallRule -DisplayName 'WpsAiKit-PureMode-*')
$tasks = @(Get-ScheduledTask | Where-Object { $_.TaskName -match '^WpsUpdateTask' -and $_.State -ne 'Disabled' })
$bloat = @(Get-Process wpscloudsvr,wpscenter,wpsnotify,wpsupdate)
[PSCustomObject]@{
  telemetryDisabled = ($common.disableGlobalInfoCollect -eq 1)
  docerMallDisabled = ($common.EnableNewDocerMall -eq 0)
  chuangkitDisabled = ($common.EnableNewMenuChuangkitDesign -eq 0)
  loginGuideMuted   = ($flogin.enableForceLogin -eq 'false' -and $flogin.isForceLoginNewDevice202111 -eq 'false')
  firewallRules     = $fw.Count
  activeUpdateTasks = $tasks.Count
  runningBloatProcs = $bloat.Count
} | ConvertTo-Json -Compress
"#;
    match hidden_ps(ps) {
        Ok(s) => serde_json::from_str::<Value>(&s).unwrap_or_else(|_| json!({ "raw": s })),
        Err(e) => json!({ "error": e }),
    }
}

pub fn apply_purify(block_outbound: bool) -> Result<Value, String> {
    let killed = kill_wps_bloat_processes();
    let fw_flag = if block_outbound { "$true" } else { "$false" };
    let ps = format!(
        r#"
$ErrorActionPreference = 'SilentlyContinue'
$blockOutbound = {fw_flag}

# 1. Official HKCU user settings (disable telemetry, ads, Docer mall, Chuangkit, login nags)
$commonKey = 'HKCU:\Software\Kingsoft\Office\6.0\common'
New-Item -Path $commonKey -Force | Out-Null
Set-ItemProperty -Path $commonKey -Name 'disableGlobalInfoCollect' -Value 1 -Type DWord
Set-ItemProperty -Path $commonKey -Name 'reportAllInfoToDataWarehouse' -Value 0 -Type DWord
Set-ItemProperty -Path $commonKey -Name 'EnableNewDocerMall' -Value 0 -Type DWord
Set-ItemProperty -Path $commonKey -Name 'EnableNewMenuChuangkitDesign' -Value 0 -Type DWord

$floginKey = 'HKCU:\Software\Kingsoft\Office\6.0\plugins\officespace\flogin'
New-Item -Path $floginKey -Force | Out-Null
Set-ItemProperty -Path $floginKey -Name 'enableForceLogin' -Value 'false' -Type String
Set-ItemProperty -Path $floginKey -Name 'enableSkipForceLogin' -Value 'true' -Type String
Set-ItemProperty -Path $floginKey -Name 'skipForceLoginTime' -Value '2147483647' -Type String
Set-ItemProperty -Path $floginKey -Name 'isForceLoginNewDevice202111' -Value 'false' -Type String
Set-ItemProperty -Path $floginKey -Name 'guidePopupCachedFeature' -Value '' -Type String
Set-ItemProperty -Path $floginKey -Name 'guideLoginShowTimes' -Value 999 -Type DWord

# 2. Disable WPS auto-update scheduled tasks
$disabledTasks = 0
Get-ScheduledTask | Where-Object {{ $_.TaskName -match '^WpsUpdateTask|^WpsWake' }} | ForEach-Object {{
    Disable-ScheduledTask -TaskName $_.TaskName -TaskPath $_.TaskPath | Out-Null
    $disabledTasks++
}}

# 3. Optional pure-offline firewall rules (blocks external WPS cloud/ad traffic while keeping 127.0.0.1 loopback open)
$fwAdded = 0
$fwNeedsAdmin = $false
if ($blockOutbound) {{
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if ($isAdmin) {{
        Get-NetFirewallRule -DisplayName 'WpsAiKit-PureMode-*' | Remove-NetFirewallRule
        $searchRoots = @(
            'C:\Program Files (x86)\Kingsoft\WPS Office',
            'C:\Program Files\Kingsoft\WPS Office',
            ($env:LOCALAPPDATA + '\Kingsoft\WPS Office')
        )
        $targets = @('wps.exe','et.exe','wpp.exe','wpscloudsvr.exe','wpscenter.exe','wpsnotify.exe','wpsupdate.exe','promecefpluginhost.exe')
        $nonLoopback = @('0.0.0.0-126.255.255.255','128.0.0.0-255.255.255.255')
        $seen = @{{}}
        foreach ($r in $searchRoots) {{
            if (Test-Path $r) {{
                Get-ChildItem -Path $r -Recurse -Include $targets -File | ForEach-Object {{
                    $p = $_.FullName
                    if (-not $seen.ContainsKey($p)) {{
                        $seen[$p] = $true
                        $ruleName = 'WpsAiKit-PureMode-' + $_.BaseName + '-' + $fwAdded
                        New-NetFirewallRule -DisplayName $ruleName -Direction Outbound -Action Block -Program $p -RemoteAddress $nonLoopback -Profile Any -Enabled True | Out-Null
                        $fwAdded++
                    }}
                }}
            }}
        }}
    }} else {{
        $fwNeedsAdmin = $true
    }}
}}

[PSCustomObject]@{{
  ok = $true
  disabledTasks = $disabledTasks
  firewallRulesAdded = $fwAdded
  firewallNeedsAdmin = $fwNeedsAdmin
}} | ConvertTo-Json -Compress
"#
    );

    let raw = hidden_ps(&ps)?;
    let mut val = serde_json::from_str::<Value>(&raw).unwrap_or_else(|_| json!({ "ok": true, "raw": raw }));
    if let Some(obj) = val.as_object_mut() {
        obj.insert("killedBloatProcs".into(), json!(killed));
        obj.insert("status".into(), get_purify_status());
    }
    Ok(val)
}

pub fn restore_purify() -> Result<Value, String> {
    let ps = r#"
$ErrorActionPreference = 'SilentlyContinue'
$commonKey = 'HKCU:\Software\Kingsoft\Office\6.0\common'
if (Test-Path $commonKey) {
    Set-ItemProperty -Path $commonKey -Name 'EnableNewDocerMall' -Value 1 -Type DWord
    Set-ItemProperty -Path $commonKey -Name 'EnableNewMenuChuangkitDesign' -Value 1 -Type DWord
}
Get-NetFirewallRule -DisplayName 'WpsAiKit-PureMode-*' | Remove-NetFirewallRule
Get-ScheduledTask | Where-Object { $_.TaskName -match '^WpsUpdateTask' } | ForEach-Object {
    Enable-ScheduledTask -TaskName $_.TaskName -TaskPath $_.TaskPath | Out-Null
}
'{"ok":true}'
"#;
    let _ = hidden_ps(ps)?;
    Ok(json!({ "ok": true, "status": get_purify_status() }))
}
