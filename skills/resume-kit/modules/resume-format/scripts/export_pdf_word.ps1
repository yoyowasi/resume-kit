param([string]$InputDocx, [string]$OutputPdf)
# DOCX → PDF (Windows + Microsoft Word). Word를 숨김 모드로 띄워 내보낸 뒤,
# 이 스크립트가 띄운 WINWORD 프로세스만 정리한다. 이미 열려 있던 Word 창이나 다른 변환 작업의 Word는 건드리지 않는다.
# 동시에 여러 번 실행되면 서로의 Word를 끄지 않도록 이름 있는 뮤텍스로 한 번에 하나씩 돌린다.
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8   # 오류 메시지가 깨지지 않게
$lock=New-Object System.Threading.Mutex($false,'Local\resume-kit-word-export')
# 앞선 변환을 최대 240000ms(4분) 기다린다. 호출하는 build_resume.py가 이 스크립트 전체에 300초 제한을 두므로,
# 그보다 짧게 기다려야 대기 실패를 exit 2로 직접 알릴 수 있다.
if (-not $lock.WaitOne(240000)) { Write-Output 'another Word export is still running'; exit 2 }
$beforeIds=@(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$mineIds=@()
$taskWord=$null
$taskDocument=$null
try {
 $taskWord=New-Object -ComObject Word.Application
 # 방금 생긴 WINWORD만 이 스크립트 몫으로 기록
 $mineIds=@(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $beforeIds -notcontains $_.Id } | ForEach-Object { $_.Id })
 $taskWord.Visible=$false
 $taskWord.DisplayAlerts=0
 $taskWord.Options.SaveNormalPrompt=$false
 $taskDocument=$taskWord.Documents.Open($InputDocx,$false,$true)
 $taskDocument.Repaginate()
 $taskPages=$taskDocument.ComputeStatistics(2)
 # IncludeDocProps=True(PDF 제목·작성자 포함), CreateBookmarks=1(제목 책갈피 생성), 나머지는 Word 기본값
 $taskDocument.ExportAsFixedFormat($OutputPdf,17,$false,0,0,1,1,0,$true,$true,1,$true,$true,$false)
 Write-Output "Word export succeeded. Pages: $taskPages"
} finally {
 if ($null -ne $taskDocument) {
  try { $taskDocument.Close(0) } catch { Write-Output "document close warning: $($_.Exception.Message)" }
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($taskDocument)
 }
 if ($null -ne $taskWord) {
  try { $taskWord.Quit() } catch { Write-Output "word quit warning: $($_.Exception.Message)" }
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($taskWord)
 }
 [GC]::Collect(); [GC]::WaitForPendingFinalizers()
 Start-Sleep -Milliseconds 1500   # Quit 뒤 Word가 스스로 끝날 시간을 1.5초 준 다음, 그래도 남은 이 스크립트 몫만 강제 종료한다
 foreach ($id in $mineIds) {
  if (Get-Process -Id $id -ErrorAction SilentlyContinue) { Write-Output "stopping leftover WINWORD pid $id"; Stop-Process -Id $id -Force }
 }
 $lock.ReleaseMutex(); $lock.Dispose()
}
