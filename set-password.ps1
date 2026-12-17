# 포상 추천 현황 — 로그인 계정 만들기·바꾸기·삭제
# 실행: 이 파일을 오른쪽 클릭 > "PowerShell에서 실행"
#   또는 powershell -ExecutionPolicy Bypass -File .\set-password.ps1
# 비밀번호 원문은 저장하지 않고, PBKDF2-SHA256 해시만 auth.js 에 씁니다.
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$authFile = Join-Path $here 'auth.js'
. (Join-Path $here 'crypto-common.ps1')   # 데이터 열쇠를 비밀번호로 잠가(wk) 함께 저장 → 로그인하면 암호화 데이터(data.enc)를 열 수 있음
$ITER = 150000

function Read-Users {
  if (-not (Test-Path $authFile)) { return @() }
  $t = [IO.File]::ReadAllText($authFile, [Text.Encoding]::UTF8)
  $m = [regex]::Match($t, 'users:\s*(\[.*?\])\s*\}', 'Singleline')
  if (-not $m.Success -or $m.Groups[1].Value -eq '[]') { return @() }
  return @($m.Groups[1].Value | ConvertFrom-Json)
}
function Write-Users($users) {
  $arr = @($users | ForEach-Object { $o = [ordered]@{ id = $_.id; salt = $_.salt; iter = [int]$_.iter; hash = $_.hash }; if ($_.ks) { $o.ks = $_.ks; $o.wk = $_.wk }; if ($_.scope) { $o.scope = $_.scope }; $o })
  $json = if ($arr.Count) { ConvertTo-Json -InputObject $arr -Compress } else { '[]' }
  $txt = "// 계정 목록 — set-password.ps1 로 만들거나 바꿉니다. 직접 고치지 마세요.`nwindow.AUTH={users:$json};`n"
  [IO.File]::WriteAllText($authFile, $txt, (New-Object Text.UTF8Encoding $false))
}
function To-Plain($sec) {
  $p = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
  try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($p) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($p) }
}
function New-Hash($pw) {
  $salt = New-Object byte[] 16
  [Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($salt)
  $kdf = New-Object Security.Cryptography.Rfc2898DeriveBytes($pw, $salt, $ITER, [Security.Cryptography.HashAlgorithmName]::SHA256)
  $hex = { param($b) -join ($b | ForEach-Object { $_.ToString('x2') }) }
  return @{ salt = (& $hex $salt); hash = (& $hex $kdf.GetBytes(32)); iter = $ITER }
}

while ($true) {
  $users = @(Read-Users)
  Write-Host ''
  Write-Host '=== 포상 추천 현황 로그인 계정 ===' -ForegroundColor Cyan
  if ($users.Count) { $users | ForEach-Object { Write-Host "  - $($_.id)$(if ($_.scope -eq 'nvn') { '  [베트남 현채인만 보기]' })" } } else { Write-Host '  (등록된 계정 없음)' -ForegroundColor Yellow }
  Write-Host ''
  Write-Host '  1) 계정 추가 / 비밀번호 바꾸기 (전체 데이터)'
  Write-Host '  2) 계정 삭제'
  Write-Host '  3) 끝내기'
  Write-Host '  4) 베트남 현채인만 보는 계정 추가 / 비밀번호 바꾸기'
  $c = Read-Host '번호 선택'
  if ($c -eq '1' -or $c -eq '4') {
    $scope = if ($c -eq '4') { 'nvn' } else { '' }
    $id = (Read-Host '아이디').Trim()
    if (-not $id) { continue }
    if ($users | Where-Object { $_.id -eq $id -and [string]$_.scope -ne $scope }) { Write-Host '이미 다른 종류로 등록된 아이디입니다. 먼저 2번으로 삭제해 주세요.' -ForegroundColor Red; continue }
    $p1 = To-Plain (Read-Host '비밀번호 (8자 이상)' -AsSecureString)
    if ($p1.Length -lt 8) {
      if (-not $scope -or $p1.Length -lt 4) { Write-Host '8자 이상으로 정해 주세요.' -ForegroundColor Red; continue }
      Write-Host '짧은 비밀번호입니다. 암호화 파일은 누구나 내려받을 수 있어, 4자리 숫자는 프로그램으로 금방 풀립니다.' -ForegroundColor Yellow
      Write-Host '풀리면 베트남 현채인의 이름·사진·추천 내용이 외부에 보일 수 있습니다 (한국 직원 데이터는 안전).' -ForegroundColor Yellow
      if ((Read-Host '그래도 이 비밀번호를 쓰려면 Y') -ne 'Y') { continue }
    }
    $p2 = To-Plain (Read-Host '비밀번호 한 번 더' -AsSecureString)
    if ($p1 -ne $p2) { Write-Host '두 비밀번호가 다릅니다.' -ForegroundColor Red; continue }
    $h = New-Hash $p1
    $hadKey = Test-Path (Join-Path $here $(if ($scope) { ".datakey-$scope" } else { '.datakey' }))
    $dk = Get-DataKey -Create -Scope $scope
    if (-not $hadKey -and @($users | Where-Object { $_.wk -and $_.id -ne $id -and [string]$_.scope -eq $scope }).Count) { Write-Host '새 데이터 열쇠를 만들었습니다. 다른 계정도 이 스크립트로 비밀번호를 다시 등록해야 데이터를 볼 수 있습니다.' -ForegroundColor Yellow }
    $ks = New-RandomBytes 16
    $wk = [Convert]::ToBase64String((Protect-Bytes $dk (Get-PasswordKey $p1 $ks) $null))
    $p1 = $null; $p2 = $null
    $users = @($users | Where-Object { $_.id -ne $id }) + @([pscustomobject]@{ id = $id; salt = $h.salt; iter = $h.iter; hash = $h.hash; ks = (ConvertTo-Hex $ks); wk = $wk; scope = $scope })
    Write-Users $users
    Write-Host "'$id' 계정을 저장했습니다." -ForegroundColor Green
  } elseif ($c -eq '2') {
    $id = (Read-Host '삭제할 아이디').Trim()
    $left = @($users | Where-Object { $_.id -ne $id })
    if ($left.Count -eq $users.Count) { Write-Host '그런 아이디가 없습니다.' -ForegroundColor Red; continue }
    Write-Users $left
    Write-Host "'$id' 계정을 삭제했습니다." -ForegroundColor Green
  } elseif ($c -eq '3' -or $c -eq '') { break }
}
Write-Host ''
Write-Host '웹 주소(GitHub)에도 반영하려면 publish.ps1 을 실행해 주세요. 데이터는 publish-data.ps1 로 올립니다.' -ForegroundColor Cyan
