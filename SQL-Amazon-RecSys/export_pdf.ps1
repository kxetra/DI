# PowerPoint가 있는 Windows에서 두 발표 자료를 PDF로 내보낸다 (GitHub 웹에서 바로 보이게).
# 사용: powershell -ExecutionPolicy Bypass -File export_pdf.ps1
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$decks = @("$root\individual\slides\individual-recsys-5.pptx", "$root\team-c3\slides\C3-team-recsys.pptx")
$ppt = New-Object -ComObject PowerPoint.Application
foreach ($d in $decks) {
    $pres = $ppt.Presentations.Open($d, $true, $false, $false)
    $pres.SaveAs([System.IO.Path]::ChangeExtension($d, ".pdf"), 32)
    $pres.Close()
    Write-Output "saved $([System.IO.Path]::ChangeExtension($d, '.pdf'))"
}
$ppt.Quit()
