# 바뀐 파일(예: auth.js 계정)을 GitHub에 올려 웹 주소에 반영합니다.
# 실행: 오른쪽 클릭 > "PowerShell에서 실행"
$ErrorActionPreference = 'Stop'
Set-Location (Split-Path -Parent $MyInvocation.MyCommand.Path)
git add -A
git diff --cached --quiet
if ($LASTEXITCODE -eq 0) { Write-Host '올릴 변경 사항이 없습니다.' -ForegroundColor Yellow }
else {
  git commit -m ("update " + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
  git push
  Write-Host '올렸습니다. 1~2분 뒤 웹 주소에 반영됩니다.' -ForegroundColor Green
}
Read-Host '엔터를 누르면 닫힙니다'
