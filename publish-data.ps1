# 포상 데이터를 암호화해서 GitHub에 올립니다 → 어느 PC에서든 로그인만 하면 데이터가 보입니다.
# 실행: 오른쪽 클릭 > "PowerShell에서 실행"   (매일 자동: register-daily.ps1)
# 올라가는 것은 암호화된 data.enc 하나뿐입니다. 원본 엑셀·워드·사진은 올라가지 않습니다.
param([switch]$NoPause)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'crypto-common.ps1')

# ===== 설정 (필요하면 여기만 고치세요) =====
$Year    = '2026'
$DataDir = 'D:\project\HR\포상'          # 응답 엑셀·직원 명부·수기 추천서(.docx)를 넣어 두는 폴더. 사진은 그 안의 '사진' 폴더
# 이 폴더 밖에 있는 최신 원본(예: OneDrive의 Forms 응답 파일). 같은 이름이 $DataDir 에도 있으면 이쪽을 씁니다
$Extra   = @('D:\OneDrive - 인지그룹\당신 곁의 히든 히어로를 추천해 주세요.xlsx')
# ==========================================

$log = Join-Path $PSScriptRoot 'publish-data.log'
function Say($t, $c = 'Gray') { Write-Host $t -ForegroundColor $c; Add-Content -Path $log -Value ("[{0}] {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $t) -Encoding UTF8 }
try {
  $key = Get-DataKey
  $files = [ordered]@{}
  if (-not (Test-Path $DataDir)) { throw "데이터 폴더가 없습니다: $DataDir" }
  Get-ChildItem -LiteralPath $DataDir -File | Where-Object { $_.Name -notlike '~$*' -and $_.Extension -match '^\.(xlsx|xls|csv|docx)$' } | ForEach-Object { $files[$_.Name] = @{ f = $_; kind = '' } }
  foreach ($p in $Extra) { if ($p -and (Test-Path -LiteralPath $p)) { $fi = Get-Item -LiteralPath $p; $files[$fi.Name] = @{ f = $fi; kind = '' } } }
  # 사진: 데이터 폴더 안 하위 폴더(예: 직원사진, 사진)의 이미지 전부
  Get-ChildItem -LiteralPath $DataDir -Directory | ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -File -Recurse } |
    Where-Object { $_.Extension -match '^\.(jpe?g|png|gif|webp|bmp)$' } | ForEach-Object { $files['사진/' + $_.Name] = @{ f = $_; kind = 'photo' } }
  if (-not $files.Count) { throw "올릴 파일이 없습니다: $DataDir" }

  # 화면에서 고친 내용(대시보드 '수정 내용 내보내기' 파일) 중 가장 최근 것
  $ed = @($DataDir, (Join-Path $env:USERPROFILE 'Downloads')) | Where-Object { Test-Path $_ } |
        ForEach-Object { Get-ChildItem -LiteralPath $_ -File -Filter '대시보드_수정내용*.json' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1

  $list = foreach ($k in $files.Keys) {
    $fi = $files[$k].f
    [ordered]@{ name = $fi.Name; kind = $files[$k].kind; lm = [int64](($fi.LastWriteTimeUtc - [datetime]'1970-01-01').TotalMilliseconds); b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($fi.FullName)) }
  }
  $obj = [ordered]@{ v = 1; t = (Get-Date).ToUniversalTime().ToString('o'); year = $Year; files = @($list); edits = $(if ($ed) { [IO.File]::ReadAllText($ed.FullName, [Text.Encoding]::UTF8) } else { $null }) }
  $json = ConvertTo-Json -InputObject $obj -Depth 4 -Compress
  $raw = [Text.Encoding]::UTF8.GetBytes($json)

  $ms = New-Object IO.MemoryStream; $gz = New-Object IO.Compression.GZipStream($ms, [IO.Compression.CompressionMode]::Compress)
  $gz.Write($raw, 0, $raw.Length); $gz.Close(); $zip = $ms.ToArray()
  # 내용이 지난번과 같으면 올리지 않음 (암호문은 매번 달라지므로 원문 지문으로 비교)
  $state = Join-Path $PSScriptRoot 'publish-data.state'
  $fpSrc = ConvertTo-Json -InputObject ([ordered]@{ year = $obj.year; files = $obj.files; edits = $obj.edits }) -Depth 4 -Compress   # 시각(t) 제외
  $fp = ConvertTo-Hex ([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($fpSrc)))
  if ((Test-Path $state) -and (Test-Path (Join-Path $PSScriptRoot 'data.enc')) -and ((Get-Content $state -Raw).Trim() -eq $fp)) { Say '바뀐 데이터가 없어 올리지 않았습니다.' 'Yellow'; if (-not $NoPause) { Read-Host '엔터를 누르면 닫힙니다' }; exit 0 }
  $magic = [Text.Encoding]::ASCII.GetBytes('AWD1')
  $enc = Protect-Bytes $zip $key $magic
  [IO.File]::WriteAllBytes((Join-Path $PSScriptRoot 'data.enc'), (Join-Bytes @($magic, $enc)))
  $names = ($list | ForEach-Object { $_.name }) -join ', '
  Say ("암호화 완료: 파일 {0}개 ({1}){2}" -f $list.Count, $names, $(if ($ed) { " + 수정 내용 " + $ed.Name } else { '' })) 'Green'

  Set-Location $PSScriptRoot
  git add data.enc
  git diff --cached --quiet
  if ($LASTEXITCODE -eq 0) { Say '바뀐 데이터가 없어 올리지 않았습니다.' 'Yellow' }
  else {
    git commit -q -m ("data " + (Get-Date -Format 'yyyy-MM-dd HH:mm')) | Out-Null
    git push -q
    if ($LASTEXITCODE -ne 0) { throw 'GitHub에 올리지 못했습니다 (git push 실패).' }
    Set-Content -Path $state -Value $fp
    Say '올렸습니다. 1~2분 뒤 웹 주소에 반영됩니다.' 'Green'
  }
} catch { Say ("오류: " + $_.Exception.Message) 'Red'; if (-not $NoPause) { Read-Host '엔터를 누르면 닫힙니다' }; exit 1 }
if (-not $NoPause) { Read-Host '엔터를 누르면 닫힙니다' }
