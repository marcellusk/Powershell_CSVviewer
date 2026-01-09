<# 
CSV Viewer (WinForms) - PS 5.1 Compatible

Fix in this version:
- Always create $script:View as a real System.Data.DataView (RowFilter will exist)
- Guards for empty/invalid CSV parse

Features:
- Load CSV into typed DataTable (better numeric/date sorting)
- Click column headers to sort
- Right-side checkbox list to show/hide columns
- Search (case-insensitive)
- Find/Replace (case-insensitive)
- Export current view to JSON/CSV (VISIBLE columns only)
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Data
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:DefaultCsvFileName = "sample.csv"

function Set-Status { param([string]$Text) $script:lblStatus.Text = $Text }
function Escape-RowFilterValue { param([string]$Text) return ($Text -replace "'", "''") }

function Infer-ColumnType {
  param([Parameter(Mandatory=$true)][string[]]$Samples)

  $nonEmpty = $Samples | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
  if ($nonEmpty.Count -eq 0) { return [string] }

  $allInt = $true
  foreach ($s in $nonEmpty) { $tmp = 0L; if (-not [int64]::TryParse($s,[ref]$tmp)) { $allInt=$false; break } }
  if ($allInt) { return [int64] }

  $allDouble = $true
  foreach ($s in $nonEmpty) { $tmp = 0.0; if (-not [double]::TryParse($s,[ref]$tmp)) { $allDouble=$false; break } }
  if ($allDouble) { return [double] }

  $allBool = $true
  foreach ($s in $nonEmpty) { $tmp = $false; if (-not [bool]::TryParse($s,[ref]$tmp)) { $allBool=$false; break } }
  if ($allBool) { return [bool] }

  $allDate = $true
  foreach ($s in $nonEmpty) { $tmp = [datetime]::MinValue; if (-not [datetime]::TryParse($s,[ref]$tmp)) { $allDate=$false; break } }
  if ($allDate) { return [datetime] }

  return [string]
}

function Build-DataTableFromCsvObjects {
  param(
    [Parameter(Mandatory=$true)][object[]]$CsvObjects,
    [int]$SampleRows = 200
  )
  $dt = New-Object System.Data.DataTable
  $dt.TableName = "CsvData"
  $dt.CaseSensitive = $false
  if (-not $CsvObjects -or $CsvObjects.Count -eq 0) { Write-Output -NoEnumerate $dt; return }

  $colNames = $CsvObjects[0].PSObject.Properties.Name
  if (-not $colNames -or $colNames.Count -eq 0) { Write-Output -NoEnumerate $dt; return }

  $typeMap = @{}
  foreach ($c in $colNames) {
    $samples = @()
    $take = [Math]::Min($SampleRows, $CsvObjects.Count)
    for ($i=0; $i -lt $take; $i++) {
      $v = $CsvObjects[$i].$c
      if ($null -eq $v) { $samples += "" } else { $samples += [string]$v }
    }
    $typeMap[$c] = (Infer-ColumnType -Samples $samples)
  }

  foreach ($c in $colNames) { [void]$dt.Columns.Add($c, $typeMap[$c]) }

  foreach ($obj in $CsvObjects) {
    $row = $dt.NewRow()
    foreach ($c in $colNames) {
      $t = $typeMap[$c]
      $raw = $obj.$c
      $s = ""
      if ($null -eq $raw) { $s = "" } else { $s = [string]$raw }

      if ([string]::IsNullOrWhiteSpace($s)) { $row[$c] = [DBNull]::Value; continue }

      try {
        if     ($t -eq [int64])    { $row[$c] = [int64]$s }
        elseif ($t -eq [double])   { $row[$c] = [double]$s }
        elseif ($t -eq [bool])     { $row[$c] = [bool]$s }
        elseif ($t -eq [datetime]) { $row[$c] = [datetime]$s }
        else                        { $row[$c] = $s }
      } catch {
        $row[$c] = $s
      }
    }
    [void]$dt.Rows.Add($row)
  }

  Write-Output -NoEnumerate $dt
}

function Configure-GridForSorting {
  foreach ($col in $grid.Columns) { $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic }
}

function Initialize-GridColumns {
  if (-not $script:DataTable) { return }

  $grid.AutoGenerateColumns = $false
  $grid.Columns.Clear()

  foreach ($c in $script:DataTable.Columns) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $name = [string]$c.ColumnName
    $col.Name = $name
    $col.DataPropertyName = $name
    $col.HeaderText = $name
    $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
    [void]$grid.Columns.Add($col)
  }
}

function Normalize-GridColumns {
  foreach ($col in $grid.Columns) {
    $name = $col.DataPropertyName
    if ([string]::IsNullOrWhiteSpace($name)) { $name = $col.Name }
    if ([string]::IsNullOrWhiteSpace($name)) { $name = $col.HeaderText }
    if ([string]::IsNullOrWhiteSpace($name)) { $name = "Column$($col.Index)" }

    if ([string]::IsNullOrWhiteSpace($col.Name)) { $col.Name = $name }
    $col.HeaderText = $name
  }
}

function Apply-HeaderVisibility {
  if (-not $grid) { return }
  $show = $true
  if ($chkShowHeaders) { $show = [bool]$chkShowHeaders.Checked }
  if ($show) {
    $grid.ColumnHeadersVisible = $true
    $grid.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::AutoSize
    if ($grid.ColumnHeadersHeight -lt 22) { $grid.ColumnHeadersHeight = 22 }
  } else {
    $grid.ColumnHeadersVisible = $false
  }
  $grid.Refresh()
}

function Adjust-TopPanelHeight {
  if (-not $topPanel -or $topPanel.AutoSize) { return }
  $maxBottom = 0
  foreach ($ctl in $topPanel.Controls) {
    if ($ctl.Bottom -gt $maxBottom) { $maxBottom = $ctl.Bottom }
  }
  $desired = $maxBottom + $topPanel.Padding.Bottom + 10
  if ($desired -gt $topPanel.Height) { $topPanel.Height = $desired }
}

function Get-CsvDelimiterFromPath {
  param([Parameter(Mandatory=$true)][string]$Path)
  $line = Get-Content -LiteralPath $Path -TotalCount 1
  if ([string]::IsNullOrWhiteSpace($line)) { return "," }
  $candidates = @(",", ";", "`t", "|")
  $best = ","
  $bestCount = -1
  foreach ($c in $candidates) {
    $count = [System.Text.RegularExpressions.Regex]::Matches($line, [Regex]::Escape($c)).Count
    if ($count -gt $bestCount) { $bestCount = $count; $best = $c }
  }
  return $best
}

function Normalize-Delimiter {
  param([string]$Delimiter)
  if ([string]::IsNullOrEmpty($Delimiter)) { return "," }
  if ($Delimiter.Length -gt 1) { return $Delimiter.Substring(0, 1) }
  return $Delimiter
}

function Get-SelectedDelimiter {
  if ($rdoDelimiterAuto -and $rdoDelimiterAuto.Checked) { return $null }
  if ($rdoDelimiterComma -and $rdoDelimiterComma.Checked) { return "," }
  if ($rdoDelimiterSemicolon -and $rdoDelimiterSemicolon.Checked) { return ";" }
  if ($rdoDelimiterPipe -and $rdoDelimiterPipe.Checked) { return "|" }
  if ($rdoDelimiterTab -and $rdoDelimiterTab.Checked) { return "`t" }
  if ($rdoDelimiterCustom -and $rdoDelimiterCustom.Checked) {
    $text = $txtDelimiterCustom.Text
    if ([string]::IsNullOrWhiteSpace($text)) { return $script:CsvDelimiterAuto }
    return (Normalize-Delimiter -Delimiter $text)
  }
  return $script:CsvDelimiterAuto
}

function Escape-CsvValue {
  param(
    [AllowNull()][string]$Value,
    [Parameter(Mandatory=$true)][string]$Delimiter
  )
  if ($null -eq $Value) { return "" }
  $needsQuote = $Value -match '[\r\n"]' -or ($Delimiter -and $Value.Contains($Delimiter))
  if ($needsQuote) { return '"' + ($Value -replace '"','""') + '"' }
  return $Value
}

function Copy-CurrentCellToClipboard {
  if (-not $grid -or -not $grid.CurrentCell) { return }
  $val = $grid.CurrentCell.Value
  if ($null -eq $val) { $val = "" }
  [System.Windows.Forms.Clipboard]::SetText([string]$val)
}

function Copy-SelectedRowsToClipboard {
  if (-not $grid) { return }
  $rows = @()
  if ($grid.SelectedRows -and $grid.SelectedRows.Count -gt 0) {
    $rows = @($grid.SelectedRows | Sort-Object Index)
  } elseif ($grid.CurrentRow) {
    $rows = @($grid.CurrentRow)
  }
  if ($rows.Count -eq 0) { return }

  $cols = $grid.Columns | Where-Object { $_.Visible } | Sort-Object DisplayIndex
  $delim = $script:CsvDelimiter
  if ([string]::IsNullOrEmpty($delim)) { $delim = "," }

  $lines = foreach ($row in $rows) {
    $values = foreach ($col in $cols) {
      $val = $row.Cells[$col.Name].Value
      Escape-CsvValue -Value ([string]$val) -Delimiter $delim
    }
    $values -join $delim
  }

  [System.Windows.Forms.Clipboard]::SetText(($lines -join "`r`n"))
}

function Apply-DelimiterSelection {
  if (-not $script:CurrentCsvPath) { return }
  if ($txtDelimiterCustom) { $txtDelimiterCustom.Enabled = $rdoDelimiterCustom.Checked }
  try {
    $delim = Get-SelectedDelimiter
    Load-CsvFile -Path $script:CurrentCsvPath -Delimiter $delim
    if ($script:CsvDelimiter -eq "`t") {
      Set-Status "Reloaded with delimiter: Tab"
    } else {
      Set-Status "Reloaded with delimiter: $script:CsvDelimiter"
    }
  } catch {
    Set-Status "Reload failed."
  }
}

function Ensure-DataView {
  if ($script:DataTable -and (-not $script:View -or -not ($script:View -is [System.Data.DataView]))) {
    $script:View = New-Object System.Data.DataView
    $script:View.Table = $script:DataTable
    $script:View.RowFilter = ""
    if ($grid) {
      $grid.DataSource = $script:View
      $grid.Refresh()
    }
  }
  return ($script:View -and ($script:View -is [System.Data.DataView]))
}

function Refresh-ColumnDropdowns {
  $cmbColumn.Items.Clear()
  [void]$cmbColumn.Items.Add("<All Columns>")
  if ($script:DataTable -and $script:DataTable.Columns.Count -gt 0) {
    foreach ($c in $script:DataTable.Columns) { [void]$cmbColumn.Items.Add([string]$c.ColumnName) }
  }
  $cmbColumn.SelectedIndex = 0

  $cmbReplaceColumn.Items.Clear()
  [void]$cmbReplaceColumn.Items.Add("<All Columns>")
  if ($script:DataTable -and $script:DataTable.Columns.Count -gt 0) {
    foreach ($c in $script:DataTable.Columns) { [void]$cmbReplaceColumn.Items.Add([string]$c.ColumnName) }
  }
  $cmbReplaceColumn.SelectedIndex = 0
}

function Refresh-ColumnChecklist {
  $clbColumns.BeginUpdate()
  try {
    $clbColumns.Items.Clear()
    if (-not $script:DataTable -or $script:DataTable.Columns.Count -eq 0) { $lblColumnsInfo.Text = "Columns: 0"; return }
    Normalize-GridColumns
    foreach ($c in $script:DataTable.Columns) {
      $name = [string]$c.ColumnName
      $visible = $true
      if ($grid.Columns.Contains($name)) { $visible = [bool]$grid.Columns[$name].Visible }
      [void]$clbColumns.Items.Add($name, $visible)
    }
    if ($clbColumns.Items.Count -gt 0) { $clbColumns.TopIndex = 0 }
    $lblColumnsInfo.Text = "Columns: $($script:DataTable.Columns.Count)"
  } finally { $clbColumns.EndUpdate() }
}

$script:ColumnVisibility = @{}
function Capture-ColumnVisibility {
  Normalize-GridColumns
  $script:ColumnVisibility = @{}
  foreach ($col in $grid.Columns) { $script:ColumnVisibility[[string]$col.Name] = [bool]$col.Visible }
}
function Restore-ColumnVisibility {
  Normalize-GridColumns
  foreach ($col in $grid.Columns) {
    $name = [string]$col.Name
    if ($script:ColumnVisibility.ContainsKey($name)) { $col.Visible = [bool]$script:ColumnVisibility[$name] } else { $col.Visible = $true }
  }
  Refresh-ColumnChecklist
}

function Get-VisibleColumnNames {
  $names = New-Object System.Collections.Generic.List[string]
  foreach ($col in $grid.Columns) { if ($col.Visible) { $names.Add([string]$col.Name) | Out-Null } }
  return $names.ToArray()
}

function Get-CurrentViewObjectsVisibleColumns {
  $visibleCols = Get-VisibleColumnNames
  $objs = New-Object System.Collections.Generic.List[object]
  foreach ($drv in $script:View) {
    $ht = @{}
    foreach ($c in $visibleCols) {
      $val = $drv.Row[$c]
      if ($val -eq [DBNull]::Value) { $ht[$c] = $null } else { $ht[$c] = $val }
    }
    $objs.Add([pscustomobject]$ht) | Out-Null
  }
  return $objs
}

function Load-CsvFile {
  param(
    [Parameter(Mandatory=$true)][string]$Path,
    [string]$Delimiter
  )

  $script:CurrentCsvPath = $Path
  $script:CsvDelimiterAuto = Get-CsvDelimiterFromPath -Path $Path
  if ([string]::IsNullOrEmpty($Delimiter)) { $Delimiter = Get-SelectedDelimiter }
  if ([string]::IsNullOrEmpty($Delimiter)) { $Delimiter = $script:CsvDelimiterAuto }
  $Delimiter = Normalize-Delimiter -Delimiter $Delimiter
  $delimiterChar = [char]$Delimiter
  $script:CsvDelimiter = [string]$delimiterChar

  $csv = Import-Csv -LiteralPath $Path -Delimiter $delimiterChar

  if (-not $csv -or $csv.Count -eq 0) {
    [System.Windows.Forms.MessageBox]::Show("CSV loaded, but contained no rows.","Load CSV") | Out-Null
    return
  }

  $script:DataTable = Build-DataTableFromCsvObjects -CsvObjects @($csv) -SampleRows 200
  if (-not $script:DataTable -or $script:DataTable.Columns.Count -eq 0) {
    throw "CSV parsed, but no columns were detected. (Delimiter issue? Not a real CSV?)"
  }

  # Create a real DataView (PS 5.1-safe constructor call)
  $script:View = New-Object System.Data.DataView
  $script:View.Table = $script:DataTable
  $script:View.RowFilter = ""

  $script:ColumnVisibility = @{}
  foreach ($c in $script:DataTable.Columns) { $script:ColumnVisibility[[string]$c.ColumnName] = $true }

  Initialize-GridColumns
  $grid.DataSource = $script:View
  $grid.Refresh()
  Apply-HeaderVisibility

  Restore-ColumnVisibility
  Refresh-ColumnDropdowns

  Set-Status "Loaded: $Path | Rows: $($script:View.Count)"
}

function Apply-SearchFilter {
  if (-not (Ensure-DataView)) { Set-Status "No CSV loaded."; return }

  $raw = $txtSearch.Text
  if ($null -eq $raw) { $raw = "" }
  $q = $raw.Trim()

  if ([string]::IsNullOrWhiteSpace($q)) {
    Reset-SearchFilter
    return
  }

  $qEsc = Escape-RowFilterValue -Text $q
  $selected = [string]$cmbColumn.SelectedItem

  if ($selected -eq "<All Columns>") {
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($c in $script:DataTable.Columns) {
      $colName = $c.ColumnName
      [void]$parts.Add("CONVERT([$colName], 'System.String') LIKE '%$qEsc%'")
    }
    $script:View.RowFilter = ($parts -join " OR ")
  } else {
    $colName = $selected
    $script:View.RowFilter = "CONVERT([$colName], 'System.String') LIKE '%$qEsc%'"
  }

  Set-Status "Filtered rows: $($script:View.Count) / $($script:DataTable.Rows.Count)"
}

function Reset-SearchFilter {
  if (-not (Ensure-DataView)) { Set-Status "No CSV loaded."; return }
  $script:View.RowFilter = ""
  if ($grid) {
    $grid.DataSource = $script:View
    $grid.Refresh()
  }
  Set-Status "Showing all rows: $($script:View.Count)"
}

function Replace-Insensitive {
  param([string]$InputText,[string]$Find,[string]$Replace)
  if ([string]::IsNullOrEmpty($Find)) { return $InputText }
  $pattern = [System.Text.RegularExpressions.Regex]::Escape($Find)
  return [System.Text.RegularExpressions.Regex]::Replace(
    $InputText,$pattern,
    [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $Replace },
    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
  )
}

function Replace-All {
  if (-not $script:View -or -not ($script:View -is [System.Data.DataView])) { Set-Status "No CSV loaded."; return }

  $find = $txtFind.Text
  if ($null -eq $find) { $find = "" }
  if ([string]::IsNullOrEmpty($find)) {
    [System.Windows.Forms.MessageBox]::Show("Enter text to find.","Find/Replace") | Out-Null
    return
  }

  $replace = $txtReplace.Text
  if ($null -eq $replace) { $replace = "" }

  $scope = [string]$cmbReplaceColumn.SelectedItem
  $onlyFiltered = [bool]$chkOnlyFilteredRows.Checked
  $visibleOnly = [bool]$chkReplaceVisibleOnly.Checked

  $targetRows = @()
  if ($onlyFiltered) { $targetRows = @($script:View) } else { foreach ($r in $script:DataTable.Rows) { $targetRows += $r } }

  $cols = @()
  if ($scope -eq "<All Columns>") {
    if ($visibleOnly) { $cols = Get-VisibleColumnNames } else { $cols = @($script:DataTable.Columns | ForEach-Object { $_.ColumnName }) }
  } else { $cols = @($scope) }

  $changedCells = 0
  foreach ($row in $targetRows) {
    $dataRow = $row
    if ($row -is [System.Data.DataRowView]) { $dataRow = $row.Row }

    foreach ($c in $cols) {
      $val = $dataRow[$c]
      if ($val -eq [DBNull]::Value) { continue }
      $s = [string]$val

      if ($s.IndexOf($find,[System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
        $new = Replace-Insensitive -InputText $s -Find $find -Replace $replace

        $colType = $script:DataTable.Columns[$c].DataType
        try {
          if     ($colType -eq [int64])    { $dataRow[$c] = [int64]$new }
          elseif ($colType -eq [double])   { $dataRow[$c] = [double]$new }
          elseif ($colType -eq [bool])     { $dataRow[$c] = [bool]$new }
          elseif ($colType -eq [datetime]) { $dataRow[$c] = [datetime]$new }
          else                              { $dataRow[$c] = $new }
        } catch {
          $dataRow[$c] = $new
        }

        $changedCells++
      }
    }
  }

  $script:DataTable.AcceptChanges()
  $grid.Refresh()
  Set-Status "Replace complete. Cells changed: $changedCells"
}

# -----------------------------
# State
# -----------------------------
$script:DataTable = $null
$script:View = $null
$script:CsvDelimiter = ","
$script:CsvDelimiterAuto = ","
$script:CsvDelimiterCustom = ","
$script:CurrentCsvPath = $null

# -----------------------------
# UI
# -----------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = "CSV Viewer (Search + Columns + Find/Replace + Export)"
$form.Size = New-Object System.Drawing.Size(1280, 760)
$form.MinimumSize = New-Object System.Drawing.Size(1000, 600)
$form.StartPosition = "CenterScreen"

$mainLayout = New-Object System.Windows.Forms.TableLayoutPanel
$mainLayout.Dock = "Fill"
$mainLayout.ColumnCount = 1
$mainLayout.RowCount = 2
[void]$mainLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$mainLayout.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$form.Controls.Add($mainLayout)

$topPanel = New-Object System.Windows.Forms.Panel
$topPanel.Dock = "Fill"
$topPanel.AutoSize = $true
$topPanel.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
$topPanel.Padding = New-Object System.Windows.Forms.Padding(10)
$mainLayout.Controls.Add($topPanel, 0, 0)

$btnLoad = New-Object System.Windows.Forms.Button
$btnLoad.Text = "Load CSV..."
$btnLoad.Width = 120
$btnLoad.Height = 30
$btnLoad.Location = New-Object System.Drawing.Point(10, 10)
$topPanel.Controls.Add($btnLoad)

$btnSaveJson = New-Object System.Windows.Forms.Button
$btnSaveJson.Text = "Save View as JSON..."
$btnSaveJson.Width = 160
$btnSaveJson.Height = 30
$btnSaveJson.Location = New-Object System.Drawing.Point(140, 10)
$topPanel.Controls.Add($btnSaveJson)

$btnSaveCsv = New-Object System.Windows.Forms.Button
$btnSaveCsv.Text = "Save View as CSV..."
$btnSaveCsv.Width = 160
$btnSaveCsv.Height = 30
$btnSaveCsv.Location = New-Object System.Drawing.Point(310, 10)
$topPanel.Controls.Add($btnSaveCsv)

$btnCopyRow = New-Object System.Windows.Forms.Button
$btnCopyRow.Text = "Copy Selected Rows"
$btnCopyRow.Width = 110
$btnCopyRow.Height = 30
$btnCopyRow.Location = New-Object System.Drawing.Point(480, 10)
$topPanel.Controls.Add($btnCopyRow)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.AutoSize = $true
$lblStatus.Location = New-Object System.Drawing.Point(610, 16)
$lblStatus.Text = "Load a CSV to begin."
$topPanel.Controls.Add($lblStatus)
$script:lblStatus = $lblStatus


$chkShowHeaders = New-Object System.Windows.Forms.CheckBox
$chkShowHeaders.Text = "Show column headers"
$chkShowHeaders.AutoSize = $true
$chkShowHeaders.Checked = $true
$chkShowHeaders.Location = New-Object System.Drawing.Point(760, 14)
$topPanel.Controls.Add($chkShowHeaders)
$lblSearch = New-Object System.Windows.Forms.Label
$lblSearch.Text = "Search:"
$lblSearch.AutoSize = $true
$lblSearch.Location = New-Object System.Drawing.Point(10, 52)
$topPanel.Controls.Add($lblSearch)

$txtSearch = New-Object System.Windows.Forms.TextBox
$txtSearch.Width = 360
$txtSearch.Location = New-Object System.Drawing.Point(70, 48)
$topPanel.Controls.Add($txtSearch)

$cmbColumn = New-Object System.Windows.Forms.ComboBox
$cmbColumn.DropDownStyle = "DropDownList"
$cmbColumn.Width = 220
$cmbColumn.Location = New-Object System.Drawing.Point(440, 48)
$topPanel.Controls.Add($cmbColumn)

$btnSearch = New-Object System.Windows.Forms.Button
$btnSearch.Text = "Search"
$btnSearch.Width = 90
$btnSearch.Height = 26
$btnSearch.Location = New-Object System.Drawing.Point(670, 47)
$topPanel.Controls.Add($btnSearch)

$btnClear = New-Object System.Windows.Forms.Button
$btnClear.Text = "Clear"
$btnClear.Width = 90
$btnClear.Height = 26
$btnClear.Location = New-Object System.Drawing.Point(765, 47)
$topPanel.Controls.Add($btnClear)

$lblFind = New-Object System.Windows.Forms.Label
$lblFind.Text = "Find:"
$lblFind.AutoSize = $true
$lblFind.Location = New-Object System.Drawing.Point(10, 82)
$topPanel.Controls.Add($lblFind)

$txtFind = New-Object System.Windows.Forms.TextBox
$txtFind.Width = 200
$txtFind.Location = New-Object System.Drawing.Point(70, 78)
$topPanel.Controls.Add($txtFind)

$lblReplace = New-Object System.Windows.Forms.Label
$lblReplace.Text = "Replace:"
$lblReplace.AutoSize = $true
$lblReplace.Location = New-Object System.Drawing.Point(280, 82)
$topPanel.Controls.Add($lblReplace)

$txtReplace = New-Object System.Windows.Forms.TextBox
$txtReplace.Width = 200
$txtReplace.Location = New-Object System.Drawing.Point(345, 78)
$topPanel.Controls.Add($txtReplace)

$cmbReplaceColumn = New-Object System.Windows.Forms.ComboBox
$cmbReplaceColumn.DropDownStyle = "DropDownList"
$cmbReplaceColumn.Width = 200
$cmbReplaceColumn.Location = New-Object System.Drawing.Point(555, 78)
$topPanel.Controls.Add($cmbReplaceColumn)

$chkOnlyFilteredRows = New-Object System.Windows.Forms.CheckBox
$chkOnlyFilteredRows.Text = "Only filtered rows"
$chkOnlyFilteredRows.AutoSize = $true
$chkOnlyFilteredRows.Checked = $true
$chkOnlyFilteredRows.Location = New-Object System.Drawing.Point(765, 80)
$topPanel.Controls.Add($chkOnlyFilteredRows)

$chkReplaceVisibleOnly = New-Object System.Windows.Forms.CheckBox
$chkReplaceVisibleOnly.Text = "Visible cols only"
$chkReplaceVisibleOnly.AutoSize = $true
$chkReplaceVisibleOnly.Checked = $true
$chkReplaceVisibleOnly.Location = New-Object System.Drawing.Point(900, 80)
$topPanel.Controls.Add($chkReplaceVisibleOnly)

$btnReplaceAll = New-Object System.Windows.Forms.Button
$btnReplaceAll.Text = "Replace All"
$btnReplaceAll.Width = 100
$btnReplaceAll.Height = 26
$btnReplaceAll.Location = New-Object System.Drawing.Point(1040, 78)
$topPanel.Controls.Add($btnReplaceAll)

$grpDelimiter = New-Object System.Windows.Forms.GroupBox
$grpDelimiter.Text = "Delimiter"
$grpDelimiter.Width = 520
$grpDelimiter.Height = 70
$grpDelimiter.Location = New-Object System.Drawing.Point(10, 108)
$topPanel.Controls.Add($grpDelimiter)

$rdoDelimiterAuto = New-Object System.Windows.Forms.RadioButton
$rdoDelimiterAuto.Text = "Auto"
$rdoDelimiterAuto.AutoSize = $true
$rdoDelimiterAuto.Location = New-Object System.Drawing.Point(10, 20)
$rdoDelimiterAuto.Checked = $true
$grpDelimiter.Controls.Add($rdoDelimiterAuto)

$rdoDelimiterComma = New-Object System.Windows.Forms.RadioButton
$rdoDelimiterComma.Text = ","
$rdoDelimiterComma.AutoSize = $true
$rdoDelimiterComma.Location = New-Object System.Drawing.Point(70, 20)
$grpDelimiter.Controls.Add($rdoDelimiterComma)

$rdoDelimiterSemicolon = New-Object System.Windows.Forms.RadioButton
$rdoDelimiterSemicolon.Text = ";"
$rdoDelimiterSemicolon.AutoSize = $true
$rdoDelimiterSemicolon.Location = New-Object System.Drawing.Point(110, 20)
$grpDelimiter.Controls.Add($rdoDelimiterSemicolon)

$rdoDelimiterPipe = New-Object System.Windows.Forms.RadioButton
$rdoDelimiterPipe.Text = "|"
$rdoDelimiterPipe.AutoSize = $true
$rdoDelimiterPipe.Location = New-Object System.Drawing.Point(150, 20)
$grpDelimiter.Controls.Add($rdoDelimiterPipe)

$rdoDelimiterTab = New-Object System.Windows.Forms.RadioButton
$rdoDelimiterTab.Text = "Tab"
$rdoDelimiterTab.AutoSize = $true
$rdoDelimiterTab.Location = New-Object System.Drawing.Point(190, 20)
$grpDelimiter.Controls.Add($rdoDelimiterTab)

$rdoDelimiterCustom = New-Object System.Windows.Forms.RadioButton
$rdoDelimiterCustom.Text = "Custom"
$rdoDelimiterCustom.AutoSize = $true
$rdoDelimiterCustom.Location = New-Object System.Drawing.Point(250, 20)
$grpDelimiter.Controls.Add($rdoDelimiterCustom)

$txtDelimiterCustom = New-Object System.Windows.Forms.TextBox
$txtDelimiterCustom.Width = 30
$txtDelimiterCustom.MaxLength = 1
$txtDelimiterCustom.Location = New-Object System.Drawing.Point(320, 18)
$txtDelimiterCustom.Text = $script:CsvDelimiterCustom
$txtDelimiterCustom.Enabled = $false
$grpDelimiter.Controls.Add($txtDelimiterCustom)

Adjust-TopPanelHeight

$split = New-Object System.Windows.Forms.SplitContainer
$split.Dock = "Fill"
$split.Orientation = [System.Windows.Forms.Orientation]::Vertical
$mainLayout.Controls.Add($split, 0, 1)

$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = "Fill"
$grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false
$grid.SelectionMode = "FullRowSelect"
$grid.MultiSelect = $true
$grid.AutoSizeColumnsMode = "Fill"
$grid.AutoGenerateColumns = $false
$grid.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::Disable
$grid.ColumnHeadersVisible = $true
$grid.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::AutoSize
$grid.RowHeadersVisible = $false
$split.Panel1.Controls.Add($grid)
$grid.Add_DataBindingComplete({
  Normalize-GridColumns
  Apply-HeaderVisibility
  Restore-ColumnVisibility
})
$grid.Add_KeyDown({
  if ($_.Control -and $_.KeyCode -eq 'C') {
    Copy-CurrentCellToClipboard
    $_.SuppressKeyPress = $true
    $_.Handled = $true
  }
})
$right = New-Object System.Windows.Forms.Panel
$right.Dock = "Fill"
$right.Padding = New-Object System.Windows.Forms.Padding(10)
$split.Panel2.Controls.Add($right)

$table = New-Object System.Windows.Forms.TableLayoutPanel
$table.Dock = "Fill"
$table.ColumnCount = 1
$table.RowCount = 4
[void]$table.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$table.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$table.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize)))
[void]$table.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$right.Controls.Add($table)

$lblColumnsTitle = New-Object System.Windows.Forms.Label
$lblColumnsTitle.Text = "Columns"
$lblColumnsTitle.Font = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
$lblColumnsTitle.AutoSize = $true
$table.Controls.Add($lblColumnsTitle, 0, 0)

$lblColumnsInfo = New-Object System.Windows.Forms.Label
$lblColumnsInfo.Text = "Columns: 0"
$lblColumnsInfo.AutoSize = $true
$table.Controls.Add($lblColumnsInfo, 0, 1)

$btnRow = New-Object System.Windows.Forms.FlowLayoutPanel
$btnRow.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
$btnRow.Dock = "Fill"
$btnRow.AutoSize = $true
$table.Controls.Add($btnRow, 0, 2)

$btnAll = New-Object System.Windows.Forms.Button
$btnAll.Text = "Show All"
$btnAll.Width = 90
$btnAll.Height = 26
$btnRow.Controls.Add($btnAll)

$btnNone = New-Object System.Windows.Forms.Button
$btnNone.Text = "Hide All"
$btnNone.Width = 90
$btnNone.Height = 26
$btnRow.Controls.Add($btnNone)

$clbColumns = New-Object System.Windows.Forms.CheckedListBox
$clbColumns.Dock = "Fill"
$clbColumns.CheckOnClick = $true
$clbColumns.HorizontalScrollbar = $true
$table.Controls.Add($clbColumns, 0, 3)

$script:lblColumnsInfo = $lblColumnsInfo
$script:clbColumns = $clbColumns

$form.Add_Shown({
  Adjust-TopPanelHeight
  $split.Panel1MinSize = 650
  $split.Panel2MinSize = 260
  $w = $split.ClientSize.Width
  $maxSplitter = $w - $split.Panel2MinSize - $split.SplitterWidth
  $preferred = $w - $split.Panel2MinSize - $split.SplitterWidth
  if ($preferred -lt $split.Panel1MinSize) { $preferred = $split.Panel1MinSize }
  if ($preferred -gt $maxSplitter) { $preferred = $maxSplitter }
  if ($preferred -gt 0) { $split.SplitterDistance = $preferred }
})

Refresh-ColumnDropdowns

# -----------------------------
# Events
# -----------------------------
$btnLoad.Add_Click({
  $ofd = New-Object System.Windows.Forms.OpenFileDialog
  $ofd.Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"
  $ofd.Title = "Select a CSV file"
  $ofd.Multiselect = $false
  if ($ofd.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

  try {
    Load-CsvFile -Path $ofd.FileName
  }
  catch {
    [System.Windows.Forms.MessageBox]::Show("Failed to load CSV.`r`n`r`n$($_.Exception.Message)", "Error",
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    Set-Status "Load failed."
  }
})

$btnCopyRow.Add_Click({
  Copy-SelectedRowsToClipboard
  Set-Status "Copied selected rows to clipboard."
})

$rdoDelimiterAuto.Add_CheckedChanged({ if ($rdoDelimiterAuto.Checked) { Apply-DelimiterSelection } })
$rdoDelimiterComma.Add_CheckedChanged({ if ($rdoDelimiterComma.Checked) { Apply-DelimiterSelection } })
$rdoDelimiterSemicolon.Add_CheckedChanged({ if ($rdoDelimiterSemicolon.Checked) { Apply-DelimiterSelection } })
$rdoDelimiterPipe.Add_CheckedChanged({ if ($rdoDelimiterPipe.Checked) { Apply-DelimiterSelection } })
$rdoDelimiterTab.Add_CheckedChanged({ if ($rdoDelimiterTab.Checked) { Apply-DelimiterSelection } })
$rdoDelimiterCustom.Add_CheckedChanged({ if ($rdoDelimiterCustom.Checked) { Apply-DelimiterSelection } })
$txtDelimiterCustom.Add_TextChanged({
  if (-not $rdoDelimiterCustom.Checked) {
    if (-not [string]::IsNullOrWhiteSpace($txtDelimiterCustom.Text)) { $rdoDelimiterCustom.Checked = $true }
    return
  }
  $script:CsvDelimiterCustom = $txtDelimiterCustom.Text
  Apply-DelimiterSelection
})
$txtDelimiterCustom.Add_Enter({ $rdoDelimiterCustom.Checked = $true })

$btnSearch.Add_Click({ Capture-ColumnVisibility; Apply-SearchFilter; Restore-ColumnVisibility })
$txtSearch.Add_KeyDown({ if ($_.KeyCode -eq "Enter") { $_.SuppressKeyPress=$true; Capture-ColumnVisibility; Apply-SearchFilter; Restore-ColumnVisibility } })
$btnClear.Add_Click({ $txtSearch.Text=""; if ($cmbColumn.Items.Count -gt 0) { $cmbColumn.SelectedIndex=0 }; Capture-ColumnVisibility; Reset-SearchFilter; Restore-ColumnVisibility })

$chkShowHeaders.Add_CheckedChanged({
  Apply-HeaderVisibility
})
$clbColumns.Add_ItemCheck({
  $idx = $_.Index
  if ($idx -lt 0 -or $idx -ge $clbColumns.Items.Count) { return }
  $colName = [string]$clbColumns.Items[$idx]
  $newVisible = ($_.NewValue -eq [System.Windows.Forms.CheckState]::Checked)
  if ($grid.Columns.Contains($colName)) { $grid.Columns[$colName].Visible = $newVisible }
  $script:ColumnVisibility[$colName] = $newVisible
})

$btnAll.Add_Click({ foreach ($col in $grid.Columns) { $col.Visible=$true; $script:ColumnVisibility[[string]$col.Name]=$true }; Refresh-ColumnChecklist })
$btnNone.Add_Click({ foreach ($col in $grid.Columns) { $col.Visible=$false; $script:ColumnVisibility[[string]$col.Name]=$false }; Refresh-ColumnChecklist })

$btnReplaceAll.Add_Click({ Capture-ColumnVisibility; Replace-All; Restore-ColumnVisibility })

$btnSaveJson.Add_Click({
  if (-not $script:View -or -not ($script:View -is [System.Data.DataView])) { [System.Windows.Forms.MessageBox]::Show("Load a CSV first.","No data") | Out-Null; return }
  $visibleCols = Get-VisibleColumnNames
  if ($visibleCols.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show("No visible columns to export.","Export") | Out-Null; return }

  $sfd = New-Object System.Windows.Forms.SaveFileDialog
  $sfd.Filter = "JSON Files (*.json)|*.json|All Files (*.*)|*.*"
  $sfd.Title = "Save view as JSON (visible columns only)"
  $sfd.FileName = "export.json"
  if ($sfd.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

  $objs = Get-CurrentViewObjectsVisibleColumns
  [System.IO.File]::WriteAllText($sfd.FileName, ($objs | ConvertTo-Json -Depth 10), [System.Text.Encoding]::UTF8)
  Set-Status "Saved JSON: $($sfd.FileName)"
})

$btnSaveCsv.Add_Click({
  if (-not $script:View -or -not ($script:View -is [System.Data.DataView])) { [System.Windows.Forms.MessageBox]::Show("Load a CSV first.","No data") | Out-Null; return }
  $visibleCols = Get-VisibleColumnNames
  if ($visibleCols.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show("No visible columns to export.","Export") | Out-Null; return }

  $sfd = New-Object System.Windows.Forms.SaveFileDialog
  $sfd.Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"
  $sfd.Title = "Save view as CSV (visible columns only)"
  $sfd.FileName = "export.csv"
  if ($sfd.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

  (Get-CurrentViewObjectsVisibleColumns) | Export-Csv -Path $sfd.FileName -NoTypeInformation -Encoding UTF8
  Set-Status "Saved CSV: $($sfd.FileName)"
})

$defaultPath = Join-Path -Path $PSScriptRoot -ChildPath $script:DefaultCsvFileName
if (Test-Path -LiteralPath $defaultPath) {
  try {
    Load-CsvFile -Path $defaultPath
  } catch {
    [System.Windows.Forms.MessageBox]::Show("Failed to auto-load $($script:DefaultCsvFileName).`r`n`r`n$($_.Exception.Message)", "Error",
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    Set-Status "Auto-load failed."
  }
}

[void]$form.ShowDialog()
