param([string]$InputDocx, [string]$OutputPdf)
# DOCX → PDF (Windows + Microsoft Word). Word를 숨김 모드로 띄워 내보낸 뒤,
# 이 스크립트가 띄운 WINWORD 프로세스만 정리한다. 이미 열려 있던 Word 창이나 다른 변환 작업의 Word는 건드리지 않는다.
# 어느 Word가 이 스크립트 몫인지 분명하지 않으면(새로 뜬 WINWORD가 하나가 아니거나 이미 창이 보이면) 아무것도 하지 않고 exit 3.
# 동시에 여러 번 실행되면 서로의 Word를 끄지 않도록 이름 있는 뮤텍스로 한 번에 하나씩 돌린다.
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8   # 오류 메시지가 깨지지 않게
$lock=New-Object System.Threading.Mutex($false,'Local\resume-kit-word-export')
# 앞선 변환을 최대 240000ms(4분) 기다린다. 호출하는 build_resume.py가 이 스크립트 전체에 300초 제한을 두므로,
# 그보다 짧게 기다려야 대기 실패를 exit 2로 직접 알릴 수 있다.
if (-not $lock.WaitOne(240000)) { Write-Output 'another Word export is still running'; exit 2 }
$beforeIds=@(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$mineId=$null
$taskWord=$null
$taskDocument=$null
$refused=$false
try {
 $taskWord=New-Object -ComObject Word.Application
 $newIds=@(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $beforeIds -notcontains $_.Id } | ForEach-Object { $_.Id })
 if ($newIds.Count -ne 1 -or $taskWord.Visible -or $taskWord.Documents.Count -ne 0 -or $taskWord.ProtectedViewWindows.Count -gt 0) {
  $refused=$true
  Write-Output "Word가 이미 열려 있거나 방금 열려 PDF 변환을 멈춤(사용 중인 Word는 건드리지 않음, 새 WINWORD: $($newIds -join ',')). 다시 실행하고, 계속 이러면 Word를 모두 닫고, 창 없는 Word가 남았는지 작업 관리자에서 확인한 뒤 실행"
 } else {
  $mineId=$newIds[0]
  $taskWord.Visible=$false
  $taskWord.DisplayAlerts=0
  $taskDocument=$taskWord.Documents.Open($InputDocx,$false,$true,$false)   # 읽기 전용. 넷째 인자는 최근 문서에 넣지 말라는 요청이지만, Windows 최근 항목에는 남을 수 있다
  $taskDocument.Repaginate()
  $taskPages=$taskDocument.ComputeStatistics(2)
  # IncludeDocProps=True(PDF 제목·작성자 포함), CreateBookmarks=1(제목 책갈피 생성), 나머지는 Word 기본값
  $taskDocument.ExportAsFixedFormat($OutputPdf,17,$false,0,0,1,1,0,$true,$true,1,$true,$true,$false)
  Write-Output "Word export succeeded. Pages: $taskPages"
 }
} finally {
 if ($null -ne $taskDocument) {
  try { $taskDocument.Close(0) } catch { Write-Output "document close warning: $($_.Exception.Message)" }
  if ([Runtime.InteropServices.Marshal]::IsComObject($taskDocument)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($taskDocument) }
 }
 if ($null -ne $taskWord) {
  if ($null -ne $mineId) {
   # 변환하는 사이 사용자가 연 문서가 이 Word에 들어왔으면 끄지 않고 넘겨준다
   $userDocs=-1
   try {
    # PowerShell은 속성 조회 오류를 던지지 않고 빈 값으로 돌려줄 때가 있다. 빈 값은 0개가 아니라 '모름'으로 본다
    $open=$taskWord.Documents.Count; $protected=$taskWord.ProtectedViewWindows.Count
    if ($null -ne $open -and $null -ne $protected) { $userDocs=$open+$protected }
   } catch { Write-Output "document count warning: $($_.Exception.Message)" }
   if ($userDocs -gt 0) {
    $mineId=$null
    try { $taskWord.DisplayAlerts=-1; $taskWord.Visible=$true } catch { Write-Output "word show warning: $($_.Exception.Message)" }
    Write-Output "이 Word에 다른 문서가 열려 있어 끄지 않음"
   } elseif ($userDocs -lt 0) {
    $mineId=$null   # 응답이 없어 사용자 문서가 있는지 알 수 없으면 끄지 않는다
    Write-Output "Word가 응답하지 않아 끄지 못함. 남아 있으면 작업 관리자에서 확인"
   } else {
    # 종료 요청이 실패하면 그사이 사용자가 쓰고 있을 수 있으므로 아래 강제 종료도 하지 않는다
    try { $taskWord.Quit() } catch { $mineId=$null; Write-Output "word quit warning: $($_.Exception.Message). 숨은 Word가 남아 있으면 작업 관리자에서 확인" }
   }
  }
  if ([Runtime.InteropServices.Marshal]::IsComObject($taskWord)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($taskWord) }
 }
 [GC]::Collect(); [GC]::WaitForPendingFinalizers()
 if ($null -ne $mineId) {
  Start-Sleep -Milliseconds 1500   # Quit 뒤 Word가 스스로 끝날 시간을 1.5초 준 다음, 그래도 남은 이 스크립트 몫만 강제 종료한다
  if (Get-Process -Id $mineId -ErrorAction SilentlyContinue) { Write-Output "stopping leftover WINWORD pid $mineId"; Stop-Process -Id $mineId -Force }
 }
 $lock.ReleaseMutex(); $lock.Dispose()
}
if ($refused) { exit 3 }
