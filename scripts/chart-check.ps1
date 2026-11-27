# Dev check (5c-2..4): open .pptx, .docx and .xlsx files in real PowerPoint / Word / Excel, describe
# every chart (type, series, axis group, point count), check its data (PowerPoint and Word: open it
# the way "Edit Data" does; Excel: change a cell the chart reads and see the chart follow), and save
# a PDF copy next to each file (<name>.<ext>.office.pdf). A file the application would offer to
# repair fails here ("could not open" / "unreadable content"); an Excel file whose charts Excel
# dropped while repairing shows "NO CHART".
# Run with Windows PowerShell 5.1:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/chart-check.ps1 <file.pptx|file.docx|file.xlsx> [...]
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Files)

function Describe-Chart($c, $where, $width, $height) {
  $series = @()
  for ($i = 1; $i -le $c.SeriesCollection().Count; $i++) {
    $s = $c.SeriesCollection($i)
    $pts = $s.Points().Count
    $series += "$($s.Name)[type=$($s.ChartType),axis=$($s.AxisGroup),pts=$pts]"
  }
  $shown = $series | Select-Object -First 4
  "   ${where}: chart type=$($c.ChartType) series=$($series.Count) legend=$($c.HasLegend) size=$([math]::Round($width/72,2))x$([math]::Round($height/72,2))in"
  "      $($shown -join '; ')$(if ($series.Count -gt 4) { ' …' })"
}

function Check-EditData($c) {
  try {
    $c.ChartData.Activate()
    $wb = $c.ChartData.Workbook
    $ws = $wb.Worksheets(1)
    $used = $ws.UsedRange
    "      Edit Data: workbook opens, $($used.Rows.Count) rows x $($used.Columns.Count) columns, B2='$($ws.Range('B2').Text)' A2='$($ws.Range('A2').Text)'"
    $wb.Close()
  } catch {
    "      Edit Data FAILED: $($_.Exception.Message)"
  }
}

# Excel: the first series' cells; change its first number and read the chart's value back.
function Check-Cells($excel, $c) {
  try {
    $s = $c.SeriesCollection(1)
    $formula = $s.Formula
    # =SERIES(name, categories, values, order): the values reference is the last one before the order
    if ($formula -notmatch ",((?:'[^']*(?:''[^']*)*'|[^,']+)!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+),\d+\)$") { "      cells: can't read $formula"; return }
    $range = $excel.Range($Matches[1])
    $first = $range.Cells(1, 1)
    $cat = $c.Axes(1)
    $catType = @{ 2 = 'text'; 3 = 'date'; -4105 = 'auto' }[[int]$cat.CategoryType]
    $old = $first.Value2
    $first.Value2 = 424242
    $now = @($s.Values)[0]
    $first.Value2 = $old
    "      $formula"
    "      x axis: $catType$(if ($cat.ReversePlotOrder) { ', reversed' }); cells drive the chart: $(if ($now -eq 424242) { 'yes' } else { "NO (chart shows $now)" }); first cell shows '$($first.Text)'"
  } catch {
    "      cells check FAILED: $($_.Exception.Message)"
  }
}

$ppt = $null
$word = $null
$excel = $null
try {
  # One Excel kept running for the whole check: Edit Data opens each chart's data in Excel, and
  # opening the next one right after closing the previous raced Excel quitting ("remote procedure
  # call failed", Word or PowerPoint gone) once a file had several charts (5c-5 panels).
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  # wildcards allowed (folder\*.pptx, folder\*.docx); sorted so the report reads in case order
  foreach ($full in ($Files | ForEach-Object { (Resolve-Path $_).Path } | Sort-Object)) {
    try {
      if ($full -like '*.pptx') {
        if (-not $ppt) { $ppt = New-Object -ComObject PowerPoint.Application }
        $pres = $ppt.Presentations.Open($full, -1, 0, 0)
        "OK      $([IO.Path]::GetFileName($full))  slides=$($pres.Slides.Count)"
        foreach ($slide in $pres.Slides) {
          foreach ($shape in $slide.Shapes) {
            if ($shape.HasChart) {
              Describe-Chart $shape.Chart "slide $($slide.SlideIndex)" $shape.Width $shape.Height
              Check-EditData $shape.Chart
            }
          }
        }
        $pres.SaveAs($full + '.office.pdf', 32) # ppSaveAsPDF
        $pres.Close()
      } elseif ($full -like '*.docx') {
        if (-not $word) {
          $word = New-Object -ComObject Word.Application
          $word.Visible = $false
          $word.DisplayAlerts = 0
        }
        # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles)
        $doc = $word.Documents.Open($full, $false, $true, $false)
        $pages = $doc.ComputeStatistics(2) # wdStatisticPages
        "OK      $([IO.Path]::GetFileName($full))  pages=$pages charts=$(@($doc.InlineShapes | Where-Object { $_.HasChart }).Count)"
        $n = 0
        foreach ($shape in $doc.InlineShapes) {
          if (-not $shape.HasChart) { continue }
          $n++
          $page = $shape.Range.Information(3) # wdActiveEndPageNumber
          Describe-Chart $shape.Chart "chart $n (page $page)" $shape.Width $shape.Height
          Check-EditData $shape.Chart
        }
        $doc.ExportAsFixedFormat($full + '.office.pdf', 17) # wdExportFormatPDF
        $doc.Close($false)
      } elseif ($full -like '*.xlsx') {
        # Open(FileName, UpdateLinks, ReadOnly)
        $wb = $excel.Workbooks.Open($full, 0, $true)
        $charts = 0
        foreach ($ws in $wb.Worksheets) { $charts += $ws.ChartObjects().Count }
        $tabs = @($wb.Worksheets | ForEach-Object { "$($_.Name)$(if ($_.ChartObjects().Count) { ' [chart]' })" }) -join ' | '
        "$(if ($charts) { 'OK    ' } else { 'NO CHART' })  $([IO.Path]::GetFileName($full))  tabs: $tabs"
        foreach ($ws in $wb.Worksheets) {
          foreach ($co in $ws.ChartObjects()) {
            Describe-Chart $co.Chart "tab '$($ws.Name)' at $($co.TopLeftCell.Address(0, 0)), prints $(if ($ws.PageSetup.PrintArea) { $ws.PageSetup.PrintArea } else { 'the whole tab' })" $co.Width $co.Height
            Check-Cells $excel $co.Chart
          }
        }
        $wb.ExportAsFixedFormat(0, $full + '.office.pdf') # xlTypePDF
        $wb.Close($false)
      } else {
        "SKIPPED $full (not .pptx, .docx or .xlsx)"
      }
    } catch {
      "FAILED  $full  $($_.Exception.Message)"
    }
  }
} finally {
  if ($ppt) { $ppt.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) }
  if ($word) { $word.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
  if ($excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
}
