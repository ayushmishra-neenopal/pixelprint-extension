# Dev tool: open .docx / .pptx files read-only in hidden Microsoft Word / PowerPoint, report
# OK or FAILED per file, and save a PDF copy next to each file (<name>.office.pdf) so the
# real application's rendering can be inspected (Phase 5e). Needs Office installed.
# Run with Windows PowerShell 5.1:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/office-check.ps1 <file> [...]
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Files)

foreach ($f in $Files) {
  $full = (Resolve-Path $f).Path
  $pdf = $full + '.office.pdf' # sample.docx.office.pdf, sample.pptx.office.pdf (no clash)
  if ($full -like '*.docx') {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try {
      # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, ..., OpenAndRepair=false, ..., NoEncodingDialog)
      $doc = $word.Documents.Open($full, $false, $true, $false)
      $doc.Fields.Update() | Out-Null # table of contents page numbers, as Word does on open
      foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
      $pages = $doc.ComputeStatistics(2) # wdStatisticPages
      $doc.ExportAsFixedFormat($pdf, 17) # wdExportFormatPDF
      "OK      $([IO.Path]::GetFileName($full))  pages=$pages  pdf=$([IO.Path]::GetFileName($pdf))"
      $doc.Close($false)
    } catch {
      "FAILED  $([IO.Path]::GetFileName($full))  $($_.Exception.Message)"
    } finally {
      $word.Quit()
      [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
  } elseif ($full -like '*.pptx') {
    $ppt = New-Object -ComObject PowerPoint.Application
    try {
      # Open(FileName, ReadOnly, Untitled, WithWindow=false)
      $pres = $ppt.Presentations.Open($full, -1, 0, 0)
      $slides = $pres.Slides.Count
      $pres.SaveAs($pdf, 32) # ppSaveAsPDF
      "OK      $([IO.Path]::GetFileName($full))  slides=$slides  pdf=$([IO.Path]::GetFileName($pdf))"
      $pres.Close()
    } catch {
      "FAILED  $([IO.Path]::GetFileName($full))  $($_.Exception.Message)"
    } finally {
      $ppt.Quit()
      [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)
    }
  } else {
    "SKIPPED $f (not .docx/.pptx)"
  }
}
