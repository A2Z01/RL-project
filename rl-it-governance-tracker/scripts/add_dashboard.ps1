<#
add_dashboard.ps1  -  STEP 4 (Windows + Microsoft Excel only)
=============================================================
openpyxl cannot create Pivot Tables or Slicers, so this script opens
output\IT_Governance_Tracker.xlsx in Excel (invisibly) and builds the
Dashboard tab the same way you would by clicking:

    Row 4-5   : 4 KPI cards (linked to Exec_Summary)
    Section 1 : Pivot "RAG by Region"         + stacked column chart + Region/Channel slicers
    Section 2 : Pivot "Overbilled POs/Vendor" + bar chart            + Region/Channel slicers
    Section 3 : Pivot "SaaS savings/Vendor"   + bar chart

Run AFTER build_workbook.py (which overwrites the file), with the workbook CLOSED:
    powershell -ExecutionPolicy Bypass -File scripts\add_dashboard.ps1
#>

$ErrorActionPreference = "Stop"
$path = Join-Path $PSScriptRoot "..\output\IT_Governance_Tracker.xlsx" | Resolve-Path
$R = [char]0x20B9                                   # the rupee sign
$INR = '"' + $R + '"#,##0'                          # Excel number format "₹"#,##0

# --- Excel constants (numbers Excel uses internally) ---
$xlDatabase = 1; $xlRowField = 1; $xlColumnField = 2; $xlPageField = 3
$xlCount = -4112; $xlSum = -4157; $xlDescending = 2
$xlColumnStacked = 52; $xlBarClustered = 57
$missing = [System.Reflection.Missing]::Value

function Get-BGR($hex) {                            # Excel colours are Blue-Green-Red
    $r = [Convert]::ToInt32($hex.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($hex.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($hex.Substring(4, 2), 16)
    return $r + 256 * $g + 65536 * $b
}

function New-Pivot($wb, $ws, $tableName, $destCell, $pivotName) {
    $cache = $wb.PivotCaches().Create($xlDatabase, $tableName, 6)
    $cache.RefreshOnFileOpen = $true               # refresh when the file opens
    return $cache.CreatePivotTable($ws.Range($destCell), $pivotName)
}

function New-PivotChart($ws, $pt, $type, $topLeft, $title) {
    $anchor = $ws.Range($topLeft)
    $shape = $ws.Shapes.AddChart2(201, $type, $anchor.Left, $anchor.Top, 430, 240)
    $chart = $shape.Chart
    $chart.SetSourceData($pt.TableRange1)          # linked to the pivot = PivotChart
    $chart.HasTitle = $true
    $chart.ChartTitle.Text = $title
    $chart.ShowAllFieldButtons = $false            # hide the grey pivot buttons on the chart
    if ($type -eq $xlBarClustered) { $chart.Axes(1).ReversePlotOrder = $true }   # biggest bar on top
    $pt.HasAutoFormat = $false                     # stop refresh from resizing our columns
    return $chart
}

function New-Slicers($wb, $ws, $pt, $suffix, $topLeft) {
    $anchor = $ws.Range($topLeft)
    $left = $anchor.Left
    foreach ($field in @("Region", "Channel")) {
        $sc = $wb.SlicerCaches.Add2($pt, $field, "Slicer_${field}_$suffix")
        $null = $sc.Slicers.Add($ws, $missing, "${field}_$suffix", $field, $anchor.Top, $left, 130, 110)
        $left += 140
    }
}

function Set-Header($ws, $cell, $text) {
    $ws.Range($cell).Value2 = $text
    $ws.Range($cell).Font.Bold = $true
    $ws.Range($cell).Font.Size = 13
    $ws.Range($cell).Font.Color = Get-BGR "041E42"
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($path.Path)
    if ($wb.ReadOnly) { throw "Workbook is open somewhere else (read-only). Close it in Excel and re-run." }
    $xl.CalculateFull()                              # make sure all formulas have values first
    $ws = $wb.Worksheets.Item("Dashboard")
    $ws.Range("A2").Value2 = "Pivots refresh when the file opens. After changing a Cover threshold: Data > Refresh All. Slicers filter the pivot next to them."
    $ws.Columns("B").ColumnWidth = 22

    # ---------- KPI cards (row 4 = label, row 5 = live value) ----------
    $cards = @(
        @("B", "C", "Red projects",           "=Exec_Summary!B5", "0"),
        @("E", "F", "Billing $R at risk",     "=Exec_Summary!C5", $INR),
        @("H", "I", "SaaS savings potential", "=Exec_Summary!D5", $INR),
        @("K", "L", "SaaS renewals due",      "=Exec_Summary!E5", "0")
    )
    foreach ($c in $cards) {
        $label = $ws.Range("$($c[0])4:$($c[1])4"); $value = $ws.Range("$($c[0])5:$($c[1])5")
        $label.Merge(); $value.Merge()
        $label.Value2 = $c[2]; $value.Formula = $c[3]; $value.NumberFormat = $c[4]
        $label.Interior.Color = Get-BGR "041E42"; $label.Font.Color = Get-BGR "FFFFFF"; $label.Font.Bold = $true
        $value.Interior.Color = Get-BGR "DDEBF7"; $value.Font.Size = 18; $value.Font.Bold = $true
        $value.Font.Color = Get-BGR "C00000"
        $label.HorizontalAlignment = -4108; $value.HorizontalAlignment = -4108   # centre
    }
    $ws.Rows(5).RowHeight = 30

    # ---------- Section 1: Project health ----------
    Set-Header $ws "B8" "1. Project Health - RAG by Region"
    $pt1 = New-Pivot $wb $ws "tblPortfolio" "B10" "ptProjectRAG"
    $pt1.PivotFields("Region").Orientation = $xlRowField
    $pt1.PivotFields("RAG").Orientation = $xlColumnField
    $null = $pt1.AddDataField($pt1.PivotFields("Project ID"), "Projects", $xlCount)
    $pt1.PivotFields("RAG").PivotItems("Red").Position = 1
    $pt1.PivotFields("RAG").PivotItems("Amber").Position = 2
    $pt1.PivotFields("RAG").PivotItems("Green").Position = 3
    $ch1 = New-PivotChart $ws $pt1 $xlColumnStacked "H8" "Projects by Region & RAG"
    $ch1.SeriesCollection("Red").Format.Fill.ForeColor.RGB = Get-BGR "C00000"
    $ch1.SeriesCollection("Amber").Format.Fill.ForeColor.RGB = Get-BGR "FFC000"
    $ch1.SeriesCollection("Green").Format.Fill.ForeColor.RGB = Get-BGR "70AD47"
    $ch1.ChartGroups(1).Overlap = 100              # stack the bars on top of each other
    $ch1.ChartGroups(1).GapWidth = 80
    $ch1.HasLegend = $true
    New-Slicers $wb $ws $pt1 "Portfolio" "P8"

    # ---------- Section 2: Overbilled POs by vendor ----------
    Set-Header $ws "B26" "2. Overbilled POs by Vendor"
    $pt2 = New-Pivot $wb $ws "tblPORecon" "B30" "ptOverbilled"
    $pt2.PivotFields("PO Status").Orientation = $xlPageField
    $pt2.PivotFields("PO Status").CurrentPage = "Overbilled"
    $pt2.PivotFields("Vendor").Orientation = $xlRowField
    $df = $pt2.AddDataField($pt2.PivotFields("Variance"), "Overbilled by ($R)", $xlSum)
    $df.NumberFormat = $INR
    $pt2.PivotFields("Vendor").AutoSort($xlDescending, "Overbilled by ($R)")
    $ch2 = New-PivotChart $ws $pt2 $xlBarClustered "H26" "Amount overbilled by Vendor ($R)"
    $ch2.HasLegend = $false
    $ch2.SeriesCollection(1).Format.Fill.ForeColor.RGB = Get-BGR "C00000"
    New-Slicers $wb $ws $pt2 "PO" "P26"

    # ---------- Section 3: SaaS savings by vendor ----------
    Set-Header $ws "B44" "3. SaaS Savings Potential by Vendor (simulated)"
    $pt3 = New-Pivot $wb $ws "tblSaaS" "B46" "ptSaaSSavings"
    $pt3.PivotFields("Vendor").Orientation = $xlRowField
    $df = $pt3.AddDataField($pt3.PivotFields("Potential Savings"), "Savings ($R)", $xlSum)
    $df.NumberFormat = $INR
    $null = $pt3.AddDataField($pt3.PivotFields("Licence ID"), "Licences", $xlCount)
    $pt3.PivotFields("Vendor").AutoSort($xlDescending, "Savings ($R)")
    $ch3 = New-PivotChart $ws $pt3 $xlBarClustered "H44" "Potential SaaS savings by Vendor ($R)"
    $null = $ch3.SeriesCollection(2).Delete()       # chart shows savings only, not the count
    $ch3.SeriesCollection(1).Format.Fill.ForeColor.RGB = Get-BGR "70AD47"

    # ---------- Finish ----------
    $ws.Columns("B").ColumnWidth = 22
    $ws.Columns("C").ColumnWidth = 17
    $ws.Columns("D").ColumnWidth = 17
    $ws.Activate()
    $wb.Windows.Item(1).DisplayGridlines = $false
    $wb.Worksheets.Item("Cover").Activate()
    $wb.Save()
    Write-Output "Dashboard added: $($path.Path)"
}
finally {
    try { if ($wb) { $wb.Close($false) }; $xl.Quit() } catch { Write-Warning "Excel closed unexpectedly - just re-run the script." }
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
