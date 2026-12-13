$ErrorActionPreference = "Stop"
$src = "C:\Users\zhixi\AppData\Local\Temp\mgmt_in.docx"
$dst = "C:\Users\zhixi\AppData\Local\Temp\mgmt_out.pdf"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $word.Documents.Open($src, $false, $false)
$doc.SaveAs([ref]$dst, [ref]17)
$doc.Close($false)
$word.Quit()
Write-Output "ok"
