# 매일 오전 9시에 publish-data.ps1 을 자동 실행하도록 Windows 작업 스케줄러에 등록합니다.
# 실행: 오른쪽 클릭 > "PowerShell에서 실행"   (그 시각에 PC가 켜져 있고 로그인되어 있어야 합니다. 꺼져 있었으면 켠 뒤 바로 실행)
# 해제: Unregister-ScheduledTask -TaskName '포상대시보드_데이터올리기' -Confirm:$false
$ErrorActionPreference = 'Stop'
$script = Join-Path $PSScriptRoot 'publish-data.ps1'
$name = '포상대시보드_데이터올리기'
$act = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -NoPause' -f $script) -WorkingDirectory $PSScriptRoot
$trg = New-ScheduledTaskTrigger -Daily -At '09:00'
$set = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 15)
Register-ScheduledTask -TaskName $name -Action $act -Trigger $trg -Settings $set -Description '포상 추천 현황: 데이터 암호화 후 GitHub 업로드' -Force | Out-Null
Write-Host "등록했습니다: 매일 09:00 '$name' (결과는 publish-data.log 에 남습니다)" -ForegroundColor Green
Read-Host '엔터를 누르면 닫힙니다'
