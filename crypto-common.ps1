# 공용 암호화 함수 (set-password.ps1, publish-data.ps1 에서 불러 씀)
# - 데이터 열쇠(.datakey): 무작위 64바이트(암호화 32 + 무결성 32). 이 PC·이 Windows 계정에서만 풀리게(DPAPI) 저장, GitHub에는 올리지 않음
# - 데이터: AES-256-CBC + HMAC-SHA256 (브라우저 WebCrypto 로 풀 수 있는 형식)
Add-Type -AssemblyName System.Security
$script:KeyFile = Join-Path $PSScriptRoot '.datakey'
$script:ITER = 150000

function New-RandomBytes([int]$n) { $b = New-Object byte[] $n; [Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($b); return ,$b }
function ConvertTo-Hex([byte[]]$b) { -join ($b | ForEach-Object { $_.ToString('x2') }) }
function Join-Bytes { param([byte[][]]$parts) $ms = New-Object IO.MemoryStream; foreach ($p in $parts) { $ms.Write($p, 0, $p.Length) }; return ,$ms.ToArray() }
function Get-Slice([byte[]]$b, [int]$start, [int]$len) { $o = New-Object byte[] $len; [Array]::Copy($b, $start, $o, 0, $len); return ,$o }

# Scope 'nvn' = 베트남 현채인 전용 데이터(data-nvn.enc)의 별도 열쇠. 이 열쇠로는 전체 데이터(data.enc)를 풀 수 없음
function Get-DataKey([switch]$Create, [string]$Scope = '') {
  $kf = if ($Scope) { $script:KeyFile + '-' + $Scope } else { $script:KeyFile }
  if (Test-Path $kf) {
    $enc = [IO.File]::ReadAllBytes($kf)
    return ,([Security.Cryptography.ProtectedData]::Unprotect($enc, $null, 'CurrentUser'))
  }
  if (-not $Create) { throw "데이터 열쇠(.datakey)가 없습니다. 먼저 set-password.ps1 로 계정을 등록해 주세요." }
  $k = New-RandomBytes 64
  [IO.File]::WriteAllBytes($kf, [Security.Cryptography.ProtectedData]::Protect($k, $null, 'CurrentUser'))
  return ,$k
}

# 암호화: 결과 = iv(16) | 암호문 | HMAC(32)  (HMAC 범위 = prefix | iv | 암호문)
function Protect-Bytes([byte[]]$plain, [byte[]]$key64, [byte[]]$prefix) {
  if (-not $prefix) { $prefix = New-Object byte[] 0 }
  $aes = [Security.Cryptography.Aes]::Create(); $aes.Mode = 'CBC'; $aes.Padding = 'PKCS7'
  $aes.Key = (Get-Slice $key64 0 32); $aes.IV = (New-RandomBytes 16)
  $ct = $aes.CreateEncryptor().TransformFinalBlock($plain, 0, $plain.Length)
  $h = New-Object Security.Cryptography.HMACSHA256 -ArgumentList (, (Get-Slice $key64 32 32))
  $mac = $h.ComputeHash((Join-Bytes @($prefix, $aes.IV, $ct)))
  return ,(Join-Bytes @($aes.IV, $ct, $mac))
}

# 비밀번호에서 열쇠 포장용 키(64바이트) 만들기
function Get-PasswordKey([string]$pw, [byte[]]$salt) {
  $kdf = New-Object Security.Cryptography.Rfc2898DeriveBytes($pw, $salt, $script:ITER, [Security.Cryptography.HashAlgorithmName]::SHA256)
  return ,($kdf.GetBytes(64))
}
