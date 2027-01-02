<#
.SYNOPSIS
The sheet review of the quick run (#706): dot-sourced by
tools\Verify-SACCR-Branch.ps1, which calls Invoke-SheetReview in its own
Excel session.
.DESCRIPTION
Invoke-SheetReview takes the development workbook the quick run built and
opened, after Test_RunAll:
1. runs Clear outputs (M_Main.ClearOutputs_Silent), takes a picture of every
   sheet into BUNDLE\sheets\NN-Sheet-cleared.png and checks every sheet;
2. runs the demonstration portfolio (M_Main.RunSACCR_Silent), checks every
   sheet again and takes a second picture, NN-Sheet-run.png.
In both states Reports is also pictured in each of its views,
NN-Reports-View-State.png, through its navigation routine (#833).
Invoke-ReportsAtScale, called after it, loads the pseudo-real portfolio of
examples\pseudo-real through TEST_Suite.ReportsAtScale, which checks the
reconciliations of the views and times each view switch into
BUNDLE\reports-scale.log, and pictures each view, NN-Reports-View-scale.png
(#839).
The checks, against docs\workbook\sheet-style.json and the roles of
docs\workbook\protection.json, are: every cell of the used range has the
style's font and vertical alignment; no cell displays ####; no cell holds a
date unless it has the style's date format; gridlines are off; the tab has the
color of the sheet's role. A picture is Range.CopyPicture pasted into a chart
of a separate temporary workbook, so never inside the copied range; the paste
is retried until the chart holds a shape, and a picture of one color only is
never counted. The results go to BUNDLE\sheet-review.txt; the function returns
its last line, RESULT=PASS or RESULT=FAIL.
#>

Set-StrictMode -Version Latest

$script:reviewPictureRows = 60
$script:reviewPictureColumns = 40
# The views of Reports, in the order of its bar: REPORT_VIEWS of src\core\CORE_Config.bas (#833).
$script:reportViews = @("Overview", "CounterpartyType", "Top10", "Limits", "NettingSet")
$script:reviewListed = 8
$script:xlCenter = -4108
$script:xlScreen = 1
$script:xlBitmap = 2
$script:xlPicture = -4147
$script:verticalNames = @{ -4108 = "center"; -4107 = "bottom"; -4160 = "top"; -4130 = "justify"; -4117 = "distributed" }

function ConvertTo-ExcelColor {
    # "RRGGBB" as Excel's color number, red + 256 * green + 65536 * blue.
    param([string]$Hex)
    $red = [Convert]::ToInt32($Hex.Substring(0, 2), 16)
    $green = [Convert]::ToInt32($Hex.Substring(2, 2), 16)
    $blue = [Convert]::ToInt32($Hex.Substring(4, 2), 16)
    return [double]($red + 256 * $green + 65536 * $blue)
}

function ConvertTo-HexColor {
    # Excel's color number as "RRGGBB".
    param([double]$Color)
    $value = [int64]$Color
    $red = [int]($value % 256)
    $green = [int](([int64][Math]::Floor($value / 256)) % 256)
    $blue = [int](([int64][Math]::Floor($value / 65536)) % 256)
    return ("{0:X2}{1:X2}{2:X2}" -f $red, $green, $blue)
}

function Get-CellArray {
    # The values of a range as a 1-based two-dimensional array, also for a
    # single cell, which Excel returns as a scalar.
    param($Range, [string]$Property)
    $value = $Range.$Property
    if ($value -is [System.Array]) {
        return , $value
    }
    $array = [System.Array]::CreateInstance([object], @(1, 1), @(1, 1))
    $array.SetValue($value, 1, 1)
    return , $array
}

function Test-Blank {
    # True when a value counts as an empty cell.
    param($Value)
    return ($null -eq $Value -or $Value -is [System.DBNull] -or ($Value -is [string] -and $Value -eq ""))
}

function Get-ContentBound {
    # The last row and column of the sheet holding a value or a formula, from
    # one read of the used range; @(0, 0) for an empty sheet.
    param($Sheet)
    $used = $Sheet.UsedRange
    $formulas = Get-CellArray $used "Formula"
    $lastRow = 0
    $lastColumn = 0
    for ($r = 1; $r -le $formulas.GetLength(0); $r++) {
        for ($c = 1; $c -le $formulas.GetLength(1); $c++) {
            if (-not (Test-Blank $formulas[$r, $c])) {
                $lastRow = [Math]::Max($lastRow, $used.Row + $r - 1)
                $lastColumn = [Math]::Max($lastColumn, $used.Column + $c - 1)
            }
        }
    }
    return @($lastRow, $lastColumn)
}

function Get-PrintArea {
    # The address of the sheet's print area, or $null when it has none. Excel
    # keeps the print area as the sheet-level name Print_Area (#1038). The
    # address is returned, not the range: PowerShell unrolls a returned Range
    # into its cells, and the picture of an array of cells fails.
    param($Sheet)
    foreach ($item in @($Sheet.Names)) {
        if (([string]$item.Name).EndsWith("!Print_Area")) {
            return [string]$item.RefersToRange.Address()
        }
    }
    return $null
}

function Format-Listed {
    # At most the first few addresses, and how many more there are.
    param([System.Collections.Generic.List[string]]$Items)
    $shown = @($Items | Select-Object -First $script:reviewListed)
    $text = $shown -join ", "
    if ($Items.Count -gt $shown.Count) {
        $text += (" and {0} more" -f ($Items.Count - $shown.Count))
    }
    return $text
}

function Test-CellStyle {
    # Cells of the used range whose font or vertical alignment differ from the
    # style: the whole range first, then each mixed column, then its cells.
    param($Sheet, [string]$Font)
    $fonts = New-Object System.Collections.Generic.List[string]
    $aligns = New-Object System.Collections.Generic.List[string]
    $used = $Sheet.UsedRange
    $wholeFont = $used.Font.Name
    $wholeAlign = $used.VerticalAlignment
    if (($wholeFont -is [string] -and $wholeFont -eq $Font) -and
        (-not ($wholeAlign -is [System.DBNull]) -and [int]$wholeAlign -eq $script:xlCenter)) {
        return @{ Fonts = $fonts; Aligns = $aligns }
    }
    # Each column as the range from its first to its last cell of the used
    # range, and each cell through Cells.Item(row, column), as Test-CellValue
    # reads them (#675: Columns.Item failed on a COM range under StrictMode).
    $rowCount = [int]$used.Rows.Count
    for ($c = 1; $c -le $used.Columns.Count; $c++) {
        $column = $Sheet.Range($used.Cells.Item(1, $c), $used.Cells.Item($rowCount, $c))
        $columnFont = $column.Font.Name
        $columnAlign = $column.VerticalAlignment
        $fontMixed = -not ($columnFont -is [string] -and $columnFont -eq $Font)
        $alignMixed = ($columnAlign -is [System.DBNull]) -or ($null -eq $columnAlign) -or [int]$columnAlign -ne $script:xlCenter
        if (-not ($fontMixed -or $alignMixed)) {
            continue
        }
        for ($r = 1; $r -le $rowCount; $r++) {
            $cell = $used.Cells.Item($r, $c)
            if ($fontMixed -and [string]$cell.Font.Name -ne $Font) {
                $fonts.Add(($cell.Address($false, $false) + " " + [string]$cell.Font.Name))
            }
            if ($alignMixed -and [int]$cell.VerticalAlignment -ne $script:xlCenter) {
                $name = $script:verticalNames[[int]$cell.VerticalAlignment]
                if ($null -eq $name) {
                    $name = [string]$cell.VerticalAlignment
                }
                $aligns.Add(($cell.Address($false, $false) + " " + $name))
            }
        }
    }
    return @{ Fonts = $fonts; Aligns = $aligns }
}

function Test-CellValue {
    # Cells showing #### (only a number or a date can) and cells holding a date
    # without the style's date format.
    param($Sheet, [string]$DateFormat)
    $hashes = New-Object System.Collections.Generic.List[string]
    $dates = New-Object System.Collections.Generic.List[string]
    $used = $Sheet.UsedRange
    $values = Get-CellArray $used "Value"
    for ($r = 1; $r -le $values.GetLength(0); $r++) {
        for ($c = 1; $c -le $values.GetLength(1); $c++) {
            $value = $values[$r, $c]
            if (-not ($value -is [double] -or $value -is [datetime] -or $value -is [decimal])) {
                continue
            }
            $cell = $used.Cells.Item($r, $c)
            if ([string]$cell.Text -match '^\s*#+\s*$') {
                $hashes.Add($cell.Address($false, $false))
            }
            if ($value -is [datetime] -and [string]$cell.NumberFormat -ne $DateFormat) {
                $dates.Add(($cell.Address($false, $false) + " " + [string]$cell.NumberFormat))
            }
        }
    }
    return @{ Hashes = $hashes; Dates = $dates }
}

function Test-PictureFile {
    # True when the PNG exists and shows more than one color.
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        return $false
    }
    Add-Type -AssemblyName System.Drawing
    $bitmap = [System.Drawing.Bitmap]::FromFile($Path)
    try {
        $first = $bitmap.GetPixel(0, 0).ToArgb()
        $stepX = [Math]::Max(1, [int]($bitmap.Width / 60))
        $stepY = [Math]::Max(1, [int]($bitmap.Height / 60))
        for ($y = 0; $y -lt $bitmap.Height; $y += $stepY) {
            for ($x = 0; $x -lt $bitmap.Width; $x += $stepX) {
                if ($bitmap.GetPixel($x, $y).ToArgb() -ne $first) {
                    return $true
                }
            }
        }
        return $false
    }
    finally {
        $bitmap.Dispose()
    }
}

function Save-SheetPicture {
    # Picture the range into Path through a chart of the temporary workbook;
    # returns the number of attempts it took, or 0 when every one failed.
    param($Sheet, $Range, $PictureSheet, [string]$Path)
    for ($attempt = 1; $attempt -le 6; $attempt++) {
        $holder = $null
        try {
            [void]$Sheet.Parent.Activate()
            [void]$Sheet.Activate()
            # A1 holds no list, so no dropdown arrow of a selected cell shows in the picture (#708).
            try {
                [void]$Sheet.Range("A1").Select()
            }
            catch {
            }
            $format = $script:xlBitmap
            if ($attempt -gt 3) {
                $format = $script:xlPicture
            }
            [void]$Range.CopyPicture($script:xlScreen, $format)
            [void]$PictureSheet.Parent.Activate()
            $holder = $PictureSheet.ChartObjects().Add(0, 0, [double]$Range.Width, [double]$Range.Height)
            [void]$holder.Activate()
            [void]$holder.Chart.Paste()
            if ($holder.Chart.Shapes.Count -gt 0) {
                if (Test-Path -LiteralPath $Path) {
                    Remove-Item -LiteralPath $Path -Force
                }
                [void]$holder.Chart.Export($Path, "PNG")
                if (Test-PictureFile $Path) {
                    return $attempt
                }
                Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
            }
        }
        catch {
            # CopyPicture or Paste failed, as they sometimes do: try again.
        }
        finally {
            if ($null -ne $holder) {
                try {
                    [void]$holder.Delete()
                }
                catch {
                }
            }
        }
        Start-Sleep -Milliseconds (300 * $attempt)
    }
    return 0
}

function Get-PictureFailureNote {
    # Why a picture may have failed, when the screen was in use (#869):
    # CopyPicture copies what the screen shows. The helpers come from
    # tools\Excel-BusyRetry.ps1, which Verify-SACCR-Branch.ps1 loads; empty
    # when they are not loaded or Excel's window was in front.
    param($Excel)
    if ($null -eq (Get-Command Get-ScreenInUseNote -ErrorAction SilentlyContinue)) {
        return ""
    }
    $note = Get-ScreenInUseNote (Get-ExcelProcessId $Excel)
    if ([string]::IsNullOrEmpty($note)) {
        return ""
    }
    return ("; " + $note + ". A run on a desktop in use is not reliable; run it again and leave the desktop alone")
}

function Save-ReportViewPictures {
    # One picture of each view of Reports (#833), shown through the workbook's
    # navigation routine (M_Main.ShowReportView_Silent): rows 1 to the last of
    # the view's block, columns A to its last; the other blocks' columns are
    # hidden, so the picture shows the view as a user sees it. The sheet is
    # left on its first view. Returns the result, the detail lines and the
    # counts of pictures and failures.
    param($Excel, $Workbook, $Sheet, [string]$State, [int]$Index, $PictureSheet, [string]$Folder)
    $qualified = "'" + $Workbook.Name + "'!"
    $details = New-Object System.Collections.Generic.List[string]
    $failed = 0
    $pictures = 0
    try {
        foreach ($view in $script:reportViews) {
            $outcome = [string]$Excel.Run($qualified + "M_Main.ShowReportView_Silent", $view)
            if (-not ($outcome.StartsWith("RESULT=SHOWN;") -or $outcome.StartsWith("RESULT=UNCHANGED;"))) {
                $details.Add(("  view " + $view + ": " + $outcome))
                $failed++
                continue
            }
            $block = $Workbook.Names.Item("Reports_" + $view).RefersToRange
            $range = $Sheet.Range($Sheet.Cells.Item(1, 1),
                                  $Sheet.Cells.Item([int]$block.Row + [int]$block.Rows.Count - 1,
                                                    [int]$block.Column + [int]$block.Columns.Count - 1))
            $file = "{0:D2}-Reports-{1}-{2}.png" -f $Index, $view, $State
            $attempts = Save-SheetPicture $Sheet $range $PictureSheet (Join-Path $Folder $file)
            if ($attempts -gt 0) {
                $pictures++
                $details.Add(("  view " + $view + ": sheets\" + $file + ", attempt " + $attempts))
            }
            else {
                $details.Add(("  view " + $view + ": sheets\" + $file + " stayed empty after every attempt"))
                $failed++
            }
        }
    }
    finally {
        [void]$Excel.Run($qualified + "M_Main.ShowReportView_Silent", $script:reportViews[0])
    }
    $result = "views PASS"
    if ($failed -gt 0) {
        $result = "views FAIL"
    }
    return @{ Result = $result; Details = $details; Pictures = $pictures; Failed = $failed }
}

function Invoke-SheetState {
    # Check and picture every sheet in one state ("cleared" or "run"); returns
    # the report lines, the number of failed checks and the pictures, those of
    # the Reports views (#833) apart.
    param($Excel, $Workbook, [string]$State, $Style, $Roles, $PictureSheet, [string]$Folder)
    $lines = New-Object System.Collections.Generic.List[string]
    $failed = 0
    $pictures = 0
    $viewPictures = 0
    $viewExpected = 0
    $index = 0
    foreach ($sheet in @($Workbook.Worksheets)) {
        # A hidden sheet, such as Lists (#863), is not shown to a user: it is neither checked nor pictured.
        if ([int]$sheet.Visible -ne -1) {
            continue
        }
        $index++
        $name = [string]$sheet.Name
        $results = New-Object System.Collections.Generic.List[string]
        $details = New-Object System.Collections.Generic.List[string]

        # A check that raises fails its sheet with the message and the line,
        # and the review goes on to the next sheet (#675).
        try {
            $cellStyle = Test-CellStyle $sheet $Style.font
            $cellValues = Test-CellValue $sheet $Style.date_format
        }
        catch {
            $lines.Add(("{0} {1}: error FAIL" -f $State, $name))
            $lines.Add(("  error: line {0}: {1}" -f $_.InvocationInfo.ScriptLineNumber, $_.Exception.Message))
            $failed++
            continue
        }
        $checks = @(
            @("font", $cellStyle.Fonts, ("not " + $Style.font)),
            @("valign", $cellStyle.Aligns, "not vertically centered"),
            @("hashes", $cellValues.Hashes, "shows ####"),
            @("dates", $cellValues.Dates, ("a date not formatted " + $Style.date_format))
        )
        foreach ($check in $checks) {
            if ($check[1].Count -eq 0) {
                $results.Add($check[0] + " PASS")
            }
            else {
                $results.Add($check[0] + " FAIL")
                $details.Add(("  " + $check[0] + ": " + $check[1].Count + " cell(s) " + $check[2] + ": " +
                              (Format-Listed $check[1])))
                $failed++
            }
        }

        [void]$Workbook.Activate()
        [void]$sheet.Activate()
        if ($Excel.ActiveWindow.DisplayGridlines) {
            $results.Add("gridlines FAIL")
            $details.Add("  gridlines: shown")
            $failed++
        }
        else {
            $results.Add("gridlines PASS")
        }
        $role = $null
        $roleEntry = $Roles.PSObject.Properties[$name]
        if ($null -ne $roleEntry) {
            $role = [string]$roleEntry.Value.role
        }
        $expected = $null
        if ($null -ne $role -and $null -ne $Style.tab_colors.PSObject.Properties[$role]) {
            $expected = [string]$Style.tab_colors.PSObject.Properties[$role].Value
        }
        $tab = $sheet.Tab.Color
        $tabHex = "none"
        if ($tab -is [double] -or $tab -is [int]) {
            $tabHex = ConvertTo-HexColor ([double]$tab)
        }
        if ($null -ne $expected -and $tabHex -eq $expected) {
            $results.Add("tab PASS")
        }
        else {
            $results.Add("tab FAIL")
            $details.Add(("  tab: " + $tabHex + ", expected " + [string]$expected + " for role " + [string]$role))
            $failed++
        }

        $bounds = Get-ContentBound $sheet
        $lastRow = [Math]::Min([Math]::Max($bounds[0], 1), $script:reviewPictureRows)
        $lastColumn = [Math]::Min([Math]::Max($bounds[1], 1), $script:reviewPictureColumns)
        $range = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($lastRow, $lastColumn))
        # A sheet with a print area, such as the Cover (#1038), is pictured as it
        # prints: its mosaic is cell fills that hold no value, which the content
        # bound does not reach. The sheet's names are read rather than PageSetup,
        # which can wait on the printer.
        $printArea = Get-PrintArea $sheet
        if ($null -ne $printArea) {
            $range = $sheet.Range($printArea)
            $lastRow = $bounds[0]
            $lastColumn = $bounds[1]
        }
        $file = "{0:D2}-{1}-{2}.png" -f $index, ($name -replace '[^A-Za-z0-9_-]', '_'), $State
        $attempts = Save-SheetPicture $sheet $range $PictureSheet (Join-Path $Folder $file)
        if ($attempts -gt 0) {
            $pictures++
            $note = ""
            if ($bounds[0] -gt $lastRow -or $bounds[1] -gt $lastColumn) {
                $note = (" (first {0} rows and {1} columns of {2} x {3})" -f $lastRow, $lastColumn, $bounds[0], $bounds[1])
            }
            $results.Add("picture PASS")
            $details.Add(("  picture: sheets\" + $file + ", " + $range.Address($false, $false) + $note +
                          ", attempt " + $attempts))
        }
        else {
            $results.Add("picture FAIL")
            $details.Add(("  picture: sheets\" + $file + " stayed empty after every attempt" + (Get-PictureFailureNote $Excel)))
            $failed++
        }
        if ($name -eq "Reports") {
            $views = Save-ReportViewPictures $Excel $Workbook $sheet $State $index $PictureSheet $Folder
            $results.Add($views.Result)
            foreach ($detail in $views.Details) {
                $details.Add($detail)
            }
            $viewPictures += $views.Pictures
            $viewExpected += $script:reportViews.Count
            $failed += $views.Failed
        }
        $lines.Add(("{0} {1}: {2}" -f $State, $name, ($results -join "; ")))
        foreach ($detail in $details) {
            $lines.Add($detail)
        }
    }
    return @{ Lines = $lines; Failed = $failed; Pictures = $pictures; Sheets = $index
              ViewPictures = $viewPictures; ViewExpected = $viewExpected }
}

# Seconds Excel is left idle, with the workbook active, before the picture
# workbook is created (#773).
$IdleSecondsBeforePictures = 2

function Invoke-SheetReview {
    # The sheet review of the quick run; writes sheet-review.txt and the
    # pictures, and returns the last line of sheet-review.txt.
    param($Excel, $Workbook, [string]$Bundle, [string]$RepoRoot, [string]$Sha)
    $styleRules = Get-Content -LiteralPath (Join-Path $RepoRoot "docs\workbook\sheet-style.json") -Raw -Encoding UTF8 |
        ConvertFrom-Json
    $roles = (Get-Content -LiteralPath (Join-Path $RepoRoot "docs\workbook\protection.json") -Raw -Encoding UTF8 |
        ConvertFrom-Json).sheets
    $folder = Join-Path $Bundle "sheets"
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    $report = New-Object System.Collections.Generic.List[string]
    $report.Add("K-SACCR sheet review of $Sha (#706), against docs\workbook\sheet-style.json")
    $qualified = "'" + $Workbook.Name + "'!"
    $pictureBook = $null
    $failed = 0
    $pictures = 0
    $viewPictures = 0
    $viewExpected = 0
    $sheets = 0
    try {
        # Let Excel run, while the workbook is active, what the suites left it
        # to do once idle: a refresh of the K-SACCR tab calls the tab's
        # callbacks, which Excel looks for in the active workbook, and with
        # the picture workbook active it stopped on "Cannot run the macro
        # 'RibbonGetEnabled'" (#773).
        [void]$Workbook.Activate()
        Start-Sleep -Seconds $IdleSecondsBeforePictures
        $pictureBook = $Excel.Workbooks.Add()
        $pictureSheet = $pictureBook.Worksheets.Item(1)
        foreach ($step in @(@("cleared", "M_Main.ClearOutputs_Silent"), @("run", "M_Main.RunSACCR_Silent"))) {
            # Only a completed operation gives a state worth reviewing: a run
            # that stopped (RESULT=STOPPED) leaves no results to picture.
            $outcome = [string]$Excel.Run($qualified + $step[1])
            $report.Add(($step[1] + ": " + $outcome))
            if (-not $outcome.StartsWith("RESULT=OK;")) {
                $report.Add(("Stopped: " + $step[1] + " did not complete; the " + $step[0] + " state is not reviewed"))
                $failed++
                break
            }
            $state = Invoke-SheetState $Excel $Workbook $step[0] $styleRules $roles $pictureSheet $folder
            foreach ($line in $state.Lines) {
                $report.Add($line)
            }
            $failed += $state.Failed
            $pictures += $state.Pictures
            $viewPictures += $state.ViewPictures
            $viewExpected += $state.ViewExpected
            $sheets = $state.Sheets
        }
    }
    catch {
        $report.Add(("Stopped: " + $_.Exception.Message))
        $failed++
    }
    finally {
        if ($null -ne $pictureBook) {
            try {
                [void]$pictureBook.Close($false)
            }
            catch {
            }
        }
        try {
            [void]$Workbook.Activate()
        }
        catch {
        }
    }
    $verdict = "PASS"
    if ($failed -gt 0 -or $pictures -ne 2 * $sheets -or $viewPictures -ne $viewExpected -or $sheets -eq 0) {
        $verdict = "FAIL"
    }
    # The pictures count the sheets of both states plus the Reports views (#833).
    $report.Add(("RESULT={0}; sheets={1}; states=2; failed_checks={2}; pictures={3}/{4}" -f
                 $verdict, $sheets, $failed, ($pictures + $viewPictures), (2 * $sheets + $viewExpected)))
    [System.IO.File]::WriteAllText((Join-Path $Bundle "sheet-review.txt"),
                                   (($report -join "`r`n") + "`r`n"), (New-Object System.Text.UTF8Encoding($false)))
    return $report[$report.Count - 1]
}

function Get-ScaleOutcome {
    # The verdict of the reports at scale: TEST_Suite.ReportsAtScale ends its outcome with "; write_errors=N",
    # the lines reports-scale.log could not take. A PASS counts only with the whole log written, so a PASS with
    # lost lines, or with no count, becomes a FAIL that says why (review of #1057). Anything else is kept.
    param([string]$Outcome)
    if (-not $Outcome.StartsWith("RESULT=PASS;")) {
        return $Outcome
    }
    $match = [regex]::Match($Outcome, '; write_errors=([0-9]+)$')
    if ($match.Success -and [int]$match.Groups[1].Value -eq 0) {
        return $Outcome
    }
    return ($Outcome -replace '^RESULT=PASS;', 'RESULT=FAIL;') + "; reports-scale.log is incomplete"
}

function Invoke-ReportsAtScale {
    # The Reports sheet at bank scale (#839), in the Excel session of the sheet
    # review and after it: TEST_Suite.ReportsAtScale loads the pseudo-real
    # portfolio, runs it, checks the reconciliations of the views and times
    # each view switch, into BUNDLE\reports-scale.log; then each view is
    # pictured, NN-Reports-View-scale.png. Returns the RESULT line of the VBA
    # with the count of pictures, RESULT=FAIL when a picture stayed empty, or
    # "not run; ..." when the branch has no pseudo-real files.
    param($Excel, $Workbook, [string]$Bundle, [string]$RepoRoot, [string]$Sha)
    $data = Join-Path $RepoRoot "examples\pseudo-real"
    if (-not (Test-Path -LiteralPath $data -PathType Container)) {
        return "not run; this branch has no examples\pseudo-real"
    }
    $qualified = "'" + $Workbook.Name + "'!"
    $outcome = Get-ScaleOutcome ([string]$Excel.Run($qualified + "TEST_Suite.ReportsAtScale", $Bundle, $Sha, $data))
    if (-not ($outcome.StartsWith("RESULT=PASS;") -or $outcome.StartsWith("RESULT=FAIL;"))) {
        return $outcome
    }
    $folder = Join-Path $Bundle "sheets"
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    $pictureBook = $null
    $views = $null
    try {
        # As in Invoke-SheetReview: the run left Excel a refresh of the K-SACCR
        # tab to do once idle, and with the picture workbook already active it
        # stopped on "Cannot run the macro 'RibbonGetEnabled'" (#773).
        [void]$Workbook.Activate()
        Start-Sleep -Seconds $IdleSecondsBeforePictures
        $pictureBook = $Excel.Workbooks.Add()
        $reports = $Workbook.Worksheets.Item("Reports")
        # The Netting set view is pictured with the netting set RunAtScale left chosen, not the prompt to choose one.
        $chosen = [string]$Workbook.Names.Item("Reports_NettingSetId").RefersToRange.Cells.Item(1, 1).Value2
        if ([string]::IsNullOrWhiteSpace($chosen)) {
            $outcome = $outcome -replace '^RESULT=PASS;', 'RESULT=FAIL;'
            $outcome += "; no netting set chosen for the picture of the Netting set view"
        }
        $views = Save-ReportViewPictures $Excel $Workbook $reports "scale" ([int]$reports.Index) `
            $pictureBook.Worksheets.Item(1) $folder
    }
    catch {
        $outcome = $outcome -replace '^RESULT=PASS;', 'RESULT=FAIL;'
        $outcome += "; pictures stopped: " + $_.Exception.Message
    }
    finally {
        if ($null -ne $pictureBook) {
            try {
                [void]$pictureBook.Close($false)
            }
            catch {
            }
        }
        try {
            [void]$Workbook.Activate()
        }
        catch {
        }
    }
    if ($null -ne $views) {
        $log = Join-Path $Bundle "reports-scale.log"
        $text = (@($views.Details | ForEach-Object { "PICTURE=" + $_.Trim() }) -join "`r`n") + "`r`n"
        [System.IO.File]::AppendAllText($log, $text, (New-Object System.Text.UTF8Encoding($false)))
        if ($views.Failed -gt 0) {
            $outcome = $outcome -replace '^RESULT=PASS;', 'RESULT=FAIL;'
        }
        $outcome += "; pictures=" + $views.Pictures + "/" + $script:reportViews.Count
    }
    return $outcome
}
