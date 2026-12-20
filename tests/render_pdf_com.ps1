param(
  [Parameter(Mandatory=$true)][string]$Pptx,
  [Parameter(Mandatory=$true)][string]$Pdf
)
$ErrorActionPreference = "Stop"
$ppt = New-Object -ComObject PowerPoint.Application
try {
  $pres = $ppt.Presentations.Open($Pptx, $true, $false, $false)
  if (Test-Path $Pdf) { Remove-Item -Force $Pdf }
  $pres.SaveAs($Pdf, 32)  # ppSaveAsPDF
  $pres.Close()
  Write-Output "PDF_OK $Pdf"
} catch {
  Write-Output ("PDF_FAIL " + $_.Exception.Message)
  exit 1
} finally {
  $ppt.Quit()
}
