param(
  [string]$RootDir = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
)

$ErrorActionPreference = 'Stop'
$certsDir = Join-Path $RootDir 'certs'
New-Item -ItemType Directory -Force -Path $certsDir | Out-Null
$certPem = Join-Path $certsDir 'cert.pem'
$keyPem  = Join-Path $certsDir 'key.pem'
$certCer = Join-Path $certsDir 'wps-ai-kit-local.cer'

# 1. Generate localhost + 127.0.0.1 self-signed cert via openssl (bundled with Git for Windows)
$openssl = @(
  'C:\Program Files\Git\usr\bin\openssl.exe',
  'C:\Program Files\Git\mingw64\bin\openssl.exe',
  (Get-Command openssl -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source)
) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1

if (-not $openssl) {
  throw '未找到 openssl.exe（请安装 Git for Windows 或 OpenSSL 后重试）'
}

if (-not (Test-Path $certPem) -or -not (Test-Path $keyPem)) {
  $cnf = Join-Path $certsDir 'openssl.cnf'
  $cnfBody = @"
[req]
default_bits = 2048
prompt = no
default_md = sha256
x509_extensions = v3_req
distinguished_name = dn

[dn]
CN = localhost

[v3_req]
basicConstraints = CA:TRUE
keyUsage = digitalSignature, keyEncipherment, keyCertSign
extendedKeyUsage = serverAuth
subjectAltName = @alt_names

[alt_names]
DNS.1 = localhost
IP.1 = 127.0.0.1
"@
  [System.IO.File]::WriteAllText($cnf, $cnfBody, (New-Object System.Text.UTF8Encoding($false)))
  & $openssl req -x509 -nodes -days 3650 -newkey rsa:2048 -keyout $keyPem -out $certPem -config $cnf 2>&1 | Out-Null
  & $openssl x509 -outform der -in $certPem -out $certCer 2>&1 | Out-Null
  Remove-Item $cnf -Force -ErrorAction SilentlyContinue
  Write-Host '[1/3] 已生成本地 HTTPS 证书 (localhost + 127.0.0.1, 10 年有效期)'
} else {
  if (-not (Test-Path $certCer)) {
    & $openssl x509 -outform der -in $certPem -out $certCer 2>&1 | Out-Null
  }
  Write-Host '[1/3] 复用已有本地 HTTPS 证书'
}

# 2. Trust cert in CurrentUser\Root (zero-admin, trusted by Office WebView2 & Windows curl)
$x509 = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($certCer)
$store = New-Object System.Security.Cryptography.X509Certificates.X509Store('Root', 'CurrentUser')
$store.Open('ReadWrite')
$exists = $store.Certificates | Where-Object { $_.Thumbprint -eq $x509.Thumbprint }
if (-not $exists) {
  $store.Add($x509)
  Write-Host ('[2/3] 已写入当前用户受信任根证书存储: ' + $x509.Thumbprint)
} else {
  Write-Host ('[2/3] 本地证书已在受信任根存储中: ' + $x509.Thumbprint)
}
$store.Close()

# 3. Register Microsoft Office 16.0 WEF Developer Sideload manifest (Word / Excel / PowerPoint)
$manifestPath = Join-Path $RootDir 'addin\office\manifest.xml'
if (-not (Test-Path $manifestPath)) {
  throw ('未找到 Office 清单文件: ' + $manifestPath)
}
$devKey = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
New-Item -Path $devKey -Force | Out-Null
New-ItemProperty -Path $devKey -Name '9c2e8a41-7b3d-4f10-8e5a-6b1c9d3f4a21' -Value $manifestPath -PropertyType String -Force | Out-Null
Write-Host ('[3/3] 已注册 Microsoft Office (Word/Excel/PowerPoint) 侧载清单: ' + $manifestPath)
