#requires -Version 5.1
# DeskCap WPS Spreadsheets COM bridge.
# One long-lived STA worker; reads JSON requests on stdin, writes prefixed JSON responses on stdout.
# ASCII-only on purpose: Windows PowerShell 5.1 misparses BOM-less UTF-8 source files.
$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[Console]::InputEncoding = $utf8
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8

$script:App = $null
$script:Owned = $false
$script:Prefix = '@@DESKCAP@@'

function Fail([string]$code, [string]$message) {
    throw ('@@' + $code + '@@' + $message)
}

function Get-Param($params, [string]$name, $default = $null) {
    if ($null -eq $params) { return $default }
    $prop = $params.PSObject.Properties[$name]
    if ($null -eq $prop) { return $default }
    if ($null -eq $prop.Value) { return $default }
    return $prop.Value
}

function Test-Param($params, [string]$name) {
    if ($null -eq $params) { return $false }
    $prop = $params.PSObject.Properties[$name]
    if ($null -eq $prop) { return $false }
    if ($null -eq $prop.Value) { return $false }
    return $true
}

function Send-Response($id, [bool]$ok, $result, [string]$code, [string]$message) {
    $err = $null
    if (-not $ok) { $err = [ordered]@{ code = $code; message = $message } }
    $payload = [ordered]@{ id = $id; ok = $ok; result = $result; error = $err }
    $json = $payload | ConvertTo-Json -Depth 30 -Compress
    [Console]::Out.WriteLine($script:Prefix + $json)
    [Console]::Out.Flush()
}

function Get-App {
    if ($null -ne $script:App) { return $script:App }
    if ($env:DESKCAP_REQUIRE_CLEAN -eq '1') {
        $conflict = $null
        try { $conflict = [System.Runtime.InteropServices.Marshal]::GetActiveObject('KET.Application') } catch { }
        if ($null -ne $conflict) {
            Fail 'WPS_ALREADY_RUNNING' 'WPS is already running and DESKCAP_REQUIRE_CLEAN=1 is set (demo/test mode refuses to touch a running WPS). Close WPS and retry.'
        }
    }
    if ($env:DESKCAP_FORCE_NEW -ne '1') {
        try {
            $existing = [System.Runtime.InteropServices.Marshal]::GetActiveObject('KET.Application')
            if ($null -ne $existing) {
                if ($env:DESKCAP_REQUIRE_OWNED -eq '1') {
                    Fail 'ATTACH_FORBIDDEN' 'A WPS instance is already running and DESKCAP_REQUIRE_OWNED=1 forbids attaching to it. Close WPS first, or run in a clean session.'
                }
                $script:App = $existing
                $script:Owned = $false
                return $script:App
            }
        } catch {
            # No running WPS automation object; fall through and create a dedicated hidden instance.
        }
    }
    $created = New-Object -ComObject KET.Application
    $script:App = $created
    $script:Owned = $true
    try { $script:App.Visible = $false } catch { }
    try { $script:App.DisplayAlerts = $false } catch { }
    return $script:App
}

function Get-Workbook($params) {
    $app = Get-App
    $name = Get-Param $params 'workbook' $null
    if ($name) {
        $count = [int]$app.Workbooks.Count
        for ($i = 1; $i -le $count; $i++) {
            $wb = $app.Workbooks.Item($i)
            $full = ''
            try { $full = [string]$wb.FullName } catch { }
            if (([string]$wb.Name -ieq [string]$name) -or ($full -ne '' -and $full -ieq [string]$name)) { return $wb }
        }
        Fail 'WORKBOOK_NOT_FOUND' ("No open workbook named '" + $name + "'.")
    }
    $active = $null
    try { $active = $app.ActiveWorkbook } catch { $active = $null }
    if ($null -eq $active) { Fail 'NO_WORKBOOK' 'No open workbook. Open a document in WPS first, or call wps_new_workbook.' }
    return $active
}

function Get-Sheet($wb, $params) {
    $name = Get-Param $params 'sheet' $null
    if ($name) {
        try {
            return $wb.Worksheets.Item([string]$name)
        } catch {
            Fail 'SHEET_NOT_FOUND' ("No worksheet named '" + $name + "' in workbook '" + $wb.Name + "'.")
        }
    }
    $s = $null
    try { $s = $wb.ActiveSheet } catch { $s = $null }
    if ($null -eq $s) {
        try { $s = $wb.Worksheets.Item(1) } catch { Fail 'NO_SHEET' 'The workbook has no worksheets.' }
    }
    return $s
}

function Get-RangeOrFail($ws, $params, [string]$paramName, [string]$code) {
    $spec = [string](Get-Param $params $paramName $null)
    try {
        # Unary comma: a multi-cell COM Range is enumerable, and a bare "return" would unroll it into an array of cells.
        return ,$ws.Range($spec)
    } catch {
        Fail $code ('Invalid range "' + $spec + '": ' + $_.Exception.Message)
    }
}

function Get-CellValue($value) {
    if ($null -eq $value) { return $null }
    if ($value -is [System.DBNull]) { return $null }
    return $value
}

function Get-Table($range) {
    $rows = New-Object System.Collections.ArrayList
    $count = [int]$range.Count
    if ($count -eq 1) {
        $row = New-Object System.Collections.ArrayList
        $v = Get-CellValue $range.Value2
        [void]$row.Add($v)
        [void]$rows.Add($row)
        return ,$rows
    }
    $vals = $range.Value2
    if ($vals -is [System.Array]) {
        $lb0 = $vals.GetLowerBound(0); $ub0 = $vals.GetUpperBound(0)
        $lb1 = $vals.GetLowerBound(1); $ub1 = $vals.GetUpperBound(1)
        for ($i = $lb0; $i -le $ub0; $i++) {
            $row = New-Object System.Collections.ArrayList
            for ($j = $lb1; $j -le $ub1; $j++) {
                [void]$row.Add((Get-CellValue $vals.GetValue($i, $j)))
            }
            [void]$rows.Add($row)
        }
        return ,$rows
    }
    # Scalar fallback (some single-row/column COM ranges arrive unboxed).
    $rCount = [int]$range.Rows.Count
    $cCount = [int]$range.Columns.Count
    for ($i = 1; $i -le $rCount; $i++) {
        $row = New-Object System.Collections.ArrayList
        for ($j = 1; $j -le $cCount; $j++) {
            [void]$row.Add((Get-CellValue $range.Cells.Item($i, $j).Value2))
        }
        [void]$rows.Add($row)
    }
    return ,$rows
}

function Get-FormulaTable($range) {
    $rows = New-Object System.Collections.ArrayList
    $count = [int]$range.Count
    if ($count -eq 1) {
        $row = New-Object System.Collections.ArrayList
        [void]$row.Add([string]$range.Formula)
        [void]$rows.Add($row)
        return ,$rows
    }
    $vals = $range.Formula
    if ($vals -is [System.Array]) {
        $lb0 = $vals.GetLowerBound(0); $ub0 = $vals.GetUpperBound(0)
        $lb1 = $vals.GetLowerBound(1); $ub1 = $vals.GetUpperBound(1)
        for ($i = $lb0; $i -le $ub0; $i++) {
            $row = New-Object System.Collections.ArrayList
            for ($j = $lb1; $j -le $ub1; $j++) {
                $v = $vals.GetValue($i, $j)
                if ($null -eq $v -or $v -is [System.DBNull]) { [void]$row.Add($null) } else { [void]$row.Add([string]$v) }
            }
            [void]$rows.Add($row)
        }
        return ,$rows
    }
    $rCount = [int]$range.Rows.Count
    $cCount = [int]$range.Columns.Count
    for ($i = 1; $i -le $rCount; $i++) {
        $row = New-Object System.Collections.ArrayList
        for ($j = 1; $j -le $cCount; $j++) {
            [void]$row.Add([string]$range.Cells.Item($i, $j).Formula)
        }
        [void]$rows.Add($row)
    }
    return ,$rows
}

function Get-ColorValue([string]$hex) {
    $h = $hex.TrimStart('#')
    $r = [Convert]::ToInt32($h.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($h.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($h.Substring(4, 2), 16)
    return ($r + ($g * 256) + ($b * 65536))
}

function Backup-Workbook($wb, [string]$tag) {
    $dataDir = $env:DESKCAP_DATA_DIR
    if (-not $dataDir) { Fail 'CONFIG_ERROR' 'DESKCAP_DATA_DIR is not set for the bridge worker.' }
    $dir = Join-Path $dataDir 'backups'
    [void](New-Item -ItemType Directory -Force -Path $dir)
    $base = [string]$wb.Name
    $base = [IO.Path]::GetFileNameWithoutExtension($base)
    # Keep Unicode letters/digits so Chinese workbook names stay recognisable in backup filenames.
    $base = [regex]::Replace($base, '[^\p{L}\p{N}._\-]', '_')
    $base = $base.Trim('_', '.', '-')
    if (-not $base) { $base = 'workbook' }
    $ext = '.xlsx'
    $full = ''
    try { $full = [string]$wb.FullName } catch { }
    if ($full) {
        $e = [IO.Path]::GetExtension($full).ToLower()
        if ($e -eq '.xlsm') { $ext = '.xlsm' }
        elseif ($e -eq '.xls') { $ext = '.xls' }
        elseif ($e -eq '.et') { $ext = '.et' }
    }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
    $path = Join-Path $dir ($stamp + '-' + $base + '-' + $tag + $ext)
    try {
    [void]$wb.SaveCopyAs($path)
    } catch {
        Fail 'BACKUP_FAILED' ('Could not create backup before changing anything: ' + $_.Exception.Message)
    }
    if (-not (Test-Path -LiteralPath $path)) { Fail 'BACKUP_FAILED' 'Backup copy was not created; operation aborted.' }
    return $path
}

function Get-SheetNames($wb) {
    $names = New-Object System.Collections.ArrayList
    for ($i = 1; $i -le [int]$wb.Worksheets.Count; $i++) {
        [void]$names.Add([string]$wb.Worksheets.Item($i).Name)
    }
    return ,$names
}

function Get-SheetIndex($wb, $ws) {
    $target = [string]$ws.Name
    for ($i = 1; $i -le [int]$wb.Worksheets.Count; $i++) {
        if ([string]$wb.Worksheets.Item($i).Name -ieq $target) { return $i }
    }
    return 0
}

function Test-SheetNameTaken($wb, [string]$name, [int]$ignoreIndex) {
    for ($i = 1; $i -le [int]$wb.Worksheets.Count; $i++) {
        if ($i -eq $ignoreIndex) { continue }
        if ([string]$wb.Worksheets.Item($i).Name -ieq $name) { return $true }
    }
    return $false
}

function Set-BorderStyle($border, [string]$style) {
    switch ($style) {
        'thin' { $border.LineStyle = 1; $border.Weight = 2 }
        'medium' { $border.LineStyle = 1; $border.Weight = -4138 }
        'thick' { $border.LineStyle = 1; $border.Weight = 4 }
        'dashed' { $border.LineStyle = -4115; $border.Weight = 2 }
        'dotted' { $border.LineStyle = -4118; $border.Weight = 2 }
        'double' { $border.LineStyle = -4119 }
        default { Fail 'INVALID_ARGUMENT' ('Unsupported border style: ' + $style) }
    }
}

function Apply-BorderPreset($rng, $spec) {
    $preset = [string]$spec.preset
    if ($preset -eq 'none') {
        foreach ($idx in @(7, 8, 9, 10, 11, 12)) {
            try { $rng.Borders.Item($idx).LineStyle = -4142 } catch { }
        }
        return
    }
    $style = [string]$spec.style
    $color = Get-ColorValue ([string]$spec.color)
    $indices = @()
    switch ($preset) {
        'all' { $indices = @(7, 8, 9, 10, 11, 12) }
        'outer' { $indices = @(7, 8, 9, 10) }
        'top' { $indices = @(8) }
        'bottom' { $indices = @(9) }
        'left' { $indices = @(7) }
        'right' { $indices = @(10) }
        default { Fail 'INVALID_ARGUMENT' ('Unsupported border preset: ' + $preset) }
    }
    foreach ($idx in $indices) {
        if ($idx -eq 11 -or $idx -eq 12) {
            # Inside borders do not exist on a single row/column; ignore those COM errors only.
            try {
                $b = $rng.Borders.Item($idx)
                Set-BorderStyle $b $style
                $b.Color = $color
            } catch { }
        } else {
            $b = $rng.Borders.Item($idx)
            Set-BorderStyle $b $style
            $b.Color = $color
        }
    }
}

function Get-ChartTypeCode([string]$type) {
    switch ($type) {
        'column' { return 51 }
        'bar' { return 57 }
        'line' { return 4 }
        'pie' { return 5 }
        default { Fail 'INVALID_ARGUMENT' ('Unsupported chart type: ' + $type); return 51 }
    }
}

function Get-ChartTypeName([int]$code) {
    switch ($code) {
        51 { return 'column' }
        57 { return 'bar' }
        4 { return 'line' }
        5 { return 'pie' }
        default { return ('other:' + [string]$code) }
    }
}

function Set-ChartTitle($chart, $value) {
    if ($null -eq $value -or [string]$value -eq '') {
        try { $chart.HasTitle = $false } catch { }
        return
    }
    $chart.HasTitle = $true
    $chart.ChartTitle.Text = [string]$value
}

function Set-ChartLegend($chart, [bool]$show) {
    $chart.HasLegend = $show
}

function Set-ChartDataLabels($chart, [bool]$show) {
    $count = 0
    try { $count = [int]$chart.SeriesCollection().Count } catch { $count = 0 }
    for ($i = 1; $i -le $count; $i++) {
        $chart.SeriesCollection($i).HasDataLabels = $show
    }
}

function Get-ChartDataLabels($chart) {
    $count = 0
    try { $count = [int]$chart.SeriesCollection().Count } catch { $count = 0 }
    for ($i = 1; $i -le $count; $i++) {
        try {
            if ([bool]$chart.SeriesCollection($i).HasDataLabels) { return $true }
        } catch { }
    }
    return $false
}

function Set-ChartAxisTitle($chart, [int]$axisIndex, $value) {
    if ($null -eq $value -or [string]$value -eq '') {
        try {
            $axis = $chart.Axes($axisIndex)
            $axis.HasTitle = $false
        } catch { }
        return
    }
    $axis = $chart.Axes($axisIndex)
    $axis.HasTitle = $true
    $axis.AxisTitle.Text = [string]$value
}

function Get-ChartObjectIndex($ws, [string]$name) {
    $count = [int]$ws.ChartObjects().Count
    for ($i = 1; $i -le $count; $i++) {
        if ([string]$ws.ChartObjects().Item($i).Name -ieq $name) { return $i }
    }
    return 0
}

function Get-ChartInfo($ws, $co, [int]$index) {
    $ch = $co.Chart
    $typeCode = 0
    try { $typeCode = [int]$ch.ChartType } catch { }
    $title = ''
    try { if ([bool]$ch.HasTitle) { $title = [string]$ch.ChartTitle.Text } } catch { }
    $legend = $false
    try { $legend = [bool]$ch.HasLegend } catch { }
    $xt = ''
    $yt = ''
    try {
        $ax = $ch.Axes(1)
        if ([bool]$ax.HasTitle) { $xt = [string]$ax.AxisTitle.Text }
    } catch { }
    try {
        $ax = $ch.Axes(2)
        if ([bool]$ax.HasTitle) { $yt = [string]$ax.AxisTitle.Text }
    } catch { }
    $anchor = ''
    try { $anchor = [string]$co.TopLeftCell.Address($false, $false) } catch { }
    $info = [ordered]@{
        index = $index
        name = [string]$co.Name
        chart_type = (Get-ChartTypeName $typeCode)
        chart_type_code = $typeCode
        title = $title
        legend = $legend
        data_labels = (Get-ChartDataLabels $ch)
        x_axis_title = $xt
        y_axis_title = $yt
        anchor_cell = $anchor
        left = [Math]::Round([double]$co.Left, 2)
        top = [Math]::Round([double]$co.Top, 2)
        width = [Math]::Round([double]$co.Width, 2)
        height = [Math]::Round([double]$co.Height, 2)
    }
    return $info
}

function Find-Chart($ws, $params) {
    $count = [int]$ws.ChartObjects().Count
    if ($count -le 0) { Fail 'CHART_NOT_FOUND' ("No charts on worksheet '" + [string]$ws.Name + "'.") }
    $names = @()
    for ($i = 1; $i -le $count; $i++) { $names += [string]$ws.ChartObjects().Item($i).Name }
    $name = Get-Param $params 'chart_name' $null
    if ($name) {
        for ($i = 1; $i -le $count; $i++) {
            $co = $ws.ChartObjects().Item($i)
            if ([string]$co.Name -ieq [string]$name) { return ,$co }
        }
        Fail 'CHART_NOT_FOUND' ("No chart named '" + [string]$name + "' on worksheet '" + [string]$ws.Name + "'. Available: " + ($names -join ', '))
    }
    if (Test-Param $params 'chart_index') {
        $idx = [int]$params.chart_index
        if ($idx -lt 1 -or $idx -gt $count) {
            Fail 'CHART_NOT_FOUND' ('chart_index ' + [string]$idx + ' is outside 1..' + [string]$count + '. Available: ' + ($names -join ', '))
        }
        return ,$ws.ChartObjects().Item($idx)
    }
    if ($count -eq 1) { return ,$ws.ChartObjects().Item(1) }
    Fail 'CHART_NAME_REQUIRED' ("Worksheet '" + [string]$ws.Name + "' has " + [string]$count + ' charts. Pass chart_name or chart_index. Available: ' + ($names -join ', '))
}

function Invoke-Status {
    $app = Get-App
    $list = New-Object System.Collections.ArrayList
    $wbCount = [int]$app.Workbooks.Count
    $activeWbName = ''
    try { if ($null -ne $app.ActiveWorkbook) { $activeWbName = [string]$app.ActiveWorkbook.Name } } catch { }
    for ($i = 1; $i -le $wbCount; $i++) {
        $wb = $app.Workbooks.Item($i)
        $full = ''
        try { $full = [string]$wb.FullName } catch { }
        $saved = $false
        try { $saved = [bool]$wb.Saved } catch { }
        $sheets = New-Object System.Collections.ArrayList
        $sc = [int]$wb.Worksheets.Count
        for ($j = 1; $j -le $sc; $j++) {
            $ws = $wb.Worksheets.Item($j)
            $u = $ws.UsedRange
            [void]$sheets.Add([ordered]@{
                name = [string]$ws.Name
                used_range = [string]$u.Address($false, $false)
                rows = [int]$u.Rows.Count
                columns = [int]$u.Columns.Count
            })
        }
        $isActive = ($activeWbName -ne '' -and ([string]$wb.Name -eq $activeWbName))
        [void]$list.Add([ordered]@{
            name = [string]$wb.Name
            path = $full
            saved = $saved
            active = $isActive
            sheets = $sheets
        })
    }
    $mode = 'attached-existing'
    if ($script:Owned) { $mode = 'dedicated-hidden' }
    $appName = ''; $appVersion = ''
    try { $appName = [string]$app.Name } catch { }
    try { $appVersion = [string]$app.Version } catch { }
    return [ordered]@{
        platform = 'win32'
        app = [ordered]@{ name = $appName; version = $appVersion; mode = $mode }
        active_workbook = $activeWbName
        workbook_count = $list.Count
        workbooks = $list
    }
}

function Invoke-NewWorkbook($params) {
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $sheetName = Get-Param $params 'sheet_name' $null
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            would_create = [ordered]@{ sheet_name = $sheetName }
            note = 'Preview only. Re-run with dry_run=false to create the workbook.'
        }
    }
    $app = Get-App
    $wb = $app.Workbooks.Add()
    if ($sheetName) {
        try {
            $wb.Worksheets.Item(1).Name = [string]$sheetName
        } catch {
            Fail 'INVALID_SHEET_NAME' ('Could not name the first worksheet: ' + $_.Exception.Message)
        }
    }
    $ws = $wb.Worksheets.Item(1)
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        note = 'Created an unsaved workbook. Call wps_save_workbook to persist it.'
    }
}

function Invoke-ReadRange($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $maxRows = [int](Get-Param $params 'max_rows' 200)
    $maxCols = [int](Get-Param $params 'max_cols' 30)
    $includeFormulas = [bool](Get-Param $params 'include_formulas' $true)
    $rangeSpec = Get-Param $params 'range' $null
    if ($rangeSpec) {
        $rng = Get-RangeOrFail $ws $params 'range' 'INVALID_RANGE'
    } else {
        $rng = $ws.UsedRange
    }
    $totalRows = [int]$rng.Rows.Count
    $totalCols = [int]$rng.Columns.Count
    $takeCols = [Math]::Min($totalCols, $maxCols)
    if ($takeCols -lt 1) { $takeCols = 1 }
    $takeRows = [Math]::Min($totalRows, $maxRows)
    $cellCapRows = [int][Math]::Floor(4000 / $takeCols)
    if ($cellCapRows -lt 1) { $cellCapRows = 1 }
    if ($takeRows -gt $cellCapRows) { $takeRows = $cellCapRows }
    if ($takeRows -lt 1) { $takeRows = 1 }
    $truncatedRows = ($takeRows -lt $totalRows)
    $truncatedCols = ($takeCols -lt $totalCols)
    $sub = $rng.Resize($takeRows, $takeCols)
    $address = [string]$sub.Address($false, $false)
    $requested = [string]$rng.Address($false, $false)
    $values = Get-Table $sub
    $out = [ordered]@{
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        range = $address
        requested_range = $requested
        row_count = $takeRows
        column_count = $takeCols
        total_rows = $totalRows
        total_columns = $totalCols
        truncated_rows = $truncatedRows
        truncated_columns = $truncatedCols
        values = $values
    }
    if ($includeFormulas) { $out['formulas'] = Get-FormulaTable $sub }
    return $out
}

function Invoke-WriteRange($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $values = $params.values
    $rows = [int]$values.Count
    $cols = [int]$values[0].Count
    $anchorRange = Get-RangeOrFail $ws $params 'range' 'INVALID_RANGE'
    $anchor = $anchorRange.Cells.Item(1, 1)
    $lastRow = [int]$anchor.Row + $rows - 1
    $lastCol = [int]$anchor.Column + $cols - 1
    $target = $ws.Range($anchor, $ws.Cells.Item($lastRow, $lastCol))
    $address = [string]$target.Address($false, $false)
    $old = Get-Table $target
    $sample = New-Object System.Collections.ArrayList
    $changed = 0
    for ($r = 0; $r -lt $rows; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $nv = $values[$r][$c]
            $ov = Get-CellValue $old[$r][$c]
            $isFormula = ($nv -is [string]) -and ([string]$nv).StartsWith('=')
            $diff = $false
            if ($isFormula) {
                $curF = ''
                try { $curF = [string]$target.Cells.Item($r + 1, $c + 1).Formula } catch { }
                if ($curF -ne [string]$nv) { $diff = $true }
            } else {
                $oldStr = ''
                if ($null -ne $ov) { $oldStr = [string]$ov }
                $newStr = [string]$nv
                if ($oldStr -ne $newStr) { $diff = $true }
            }
            if ($diff) {
                $changed++
                if ($sample.Count -lt 30) {
                    $cellAddr = [string]$target.Cells.Item($r + 1, $c + 1).Address($false, $false)
                    [void]$sample.Add([ordered]@{ cell = $cellAddr; from = $ov; to = $nv })
                }
            }
        }
    }
    $dry = [bool](Get-Param $params 'dry_run' $true)
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            range = $address
            rows = $rows
            columns = $cols
            changed_count = $changed
            sample_changes = $sample
            note = 'Preview only. Re-run with dry_run=false to apply.'
        }
    }
    $backup = Backup-Workbook $wb 'write'
    $arr = New-Object 'object[,]' $rows, $cols
    for ($r = 0; $r -lt $rows; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $arr[$r, $c] = $values[$r][$c]
        }
    }
    $bulkOk = $true
    try {
        $target.Value2 = $arr
    } catch {
        $bulkOk = $false
    }
    if (-not $bulkOk) {
        for ($r = 0; $r -lt $rows; $r++) {
            for ($c = 0; $c -lt $cols; $c++) {
                $cell = $target.Cells.Item($r + 1, $c + 1)
                try {
                    $cell.Value2 = $values[$r][$c]
                } catch {
                    Fail 'WRITE_FAILED' ('Could not write cell ' + [string]$cell.Address($false, $false) + ': ' + $_.Exception.Message)
                }
            }
        }
    }
    for ($r = 0; $r -lt $rows; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $nv = $values[$r][$c]
            if (($nv -is [string]) -and ([string]$nv).StartsWith('=')) {
                try {
                    $target.Cells.Item($r + 1, $c + 1).Formula = [string]$nv
                } catch {
                    Fail 'WRITE_FAILED' ('Could not set formula in cell ' + [string]$target.Cells.Item($r + 1, $c + 1).Address($false, $false) + ': ' + $_.Exception.Message)
                }
            }
        }
    }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        range = $address
        rows = $rows
        columns = $cols
        changed_count = $changed
        backup = $backup
        sample_changes = $sample
    }
}

function Invoke-FormatRange($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $rng = Get-RangeOrFail $ws $params 'range' 'INVALID_RANGE'
    $address = [string]$rng.Address($false, $false)
    $fmt = [ordered]@{}
    foreach ($k in @('bold', 'number_format', 'bg_color', 'font_color', 'font_size', 'wrap_text', 'horizontal_alignment', 'vertical_alignment', 'column_width', 'row_height', 'borders')) {
        if (Test-Param $params $k) { $fmt[$k] = $params.PSObject.Properties[$k].Value }
    }
    $dry = [bool](Get-Param $params 'dry_run' $true)
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            range = $address
            format = $fmt
            note = 'Preview only. Re-run with dry_run=false to apply.'
        }
    }
    $backup = Backup-Workbook $wb 'format'
    try {
        if (Test-Param $params 'bold') { $rng.Font.Bold = [bool]$params.bold }
        if (Test-Param $params 'number_format') { $rng.NumberFormat = [string]$params.number_format }
        if (Test-Param $params 'bg_color') { $rng.Interior.Color = Get-ColorValue ([string]$params.bg_color) }
        if (Test-Param $params 'font_color') { $rng.Font.Color = Get-ColorValue ([string]$params.font_color) }
        if (Test-Param $params 'font_size') { $rng.Font.Size = [double]$params.font_size }
        if (Test-Param $params 'wrap_text') { $rng.WrapText = [bool]$params.wrap_text }
        if (Test-Param $params 'horizontal_alignment') {
            $alignMap = @{ left = -4131; center = -4108; right = -4152 }
            $rng.HorizontalAlignment = $alignMap[[string]$params.horizontal_alignment]
        }
        if (Test-Param $params 'vertical_alignment') {
            $valignMap = @{ top = -4160; center = -4108; bottom = -4109 }
            $rng.VerticalAlignment = $valignMap[[string]$params.vertical_alignment]
        }
        if (Test-Param $params 'column_width') {
            $cc = [int]$rng.Columns.Count
            for ($c = 1; $c -le $cc; $c++) {
                $rng.Columns.Item($c).ColumnWidth = [double]$params.column_width
            }
        }
        if (Test-Param $params 'row_height') {
            $rc = [int]$rng.Rows.Count
            for ($r = 1; $r -le $rc; $r++) {
                $rng.Rows.Item($r).RowHeight = [double]$params.row_height
            }
        }
        if (Test-Param $params 'borders') {
            Apply-BorderPreset $rng $params.borders
        }
    } catch {
        Fail 'FORMAT_FAILED' ('Formatting failed: ' + $_.Exception.Message)
    }
    $verified = [ordered]@{}
    try { $verified['bold'] = [bool]$rng.Font.Bold } catch { }
    try { $verified['number_format'] = [string]$rng.NumberFormat } catch { }
    try { $verified['bg_color_value'] = [int]$rng.Interior.Color } catch { }
    try { $verified['font_color_value'] = [int]$rng.Font.Color } catch { }
    try { $verified['font_size'] = [double]$rng.Font.Size } catch { }
    try { $verified['wrap_text'] = [bool]$rng.WrapText } catch { }
    try { $verified['horizontal_alignment'] = [int]$rng.HorizontalAlignment } catch { }
    try { $verified['vertical_alignment'] = [int]$rng.VerticalAlignment } catch { }
    try { $verified['column_width'] = [double]$rng.Columns.Item(1).ColumnWidth } catch { }
    try { $verified['row_height'] = [double]$rng.Rows.Item(1).RowHeight } catch { }
    try {
        $verified['borders'] = [ordered]@{
            top = [int]$rng.Borders.Item(8).LineStyle
            bottom = [int]$rng.Borders.Item(9).LineStyle
            left = [int]$rng.Borders.Item(7).LineStyle
            right = [int]$rng.Borders.Item(10).LineStyle
        }
    } catch { }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        range = $address
        format = $fmt
        backup = $backup
        verified = $verified
    }
}

function Invoke-FilterRange($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $rng = Get-RangeOrFail $ws $params 'range' 'INVALID_RANGE'
    $address = [string]$rng.Address($false, $false)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $clear = [bool](Get-Param $params 'clear' $false)
    if ($clear) {
        if ($dry) {
            return [ordered]@{
                dryRun = $true
                applied = $false
                workbook = [string]$wb.Name
                sheet = [string]$ws.Name
                range = $address
                clear = $true
                note = 'Preview only. Re-run with dry_run=false to clear the AutoFilter.'
            }
        }
        $backup = Backup-Workbook $wb 'filter-clear'
        try { $ws.AutoFilterMode = $false } catch { Fail 'FILTER_FAILED' ('Could not clear AutoFilter: ' + $_.Exception.Message) }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            range = $address
            clear = $true
            auto_filter_mode = [bool]$ws.AutoFilterMode
            backup = $backup
        }
    }
    $field = [int]$params.field
    $criteria = [string]$params.criteria
    $filterInfo = [ordered]@{ field = $field; criteria = $criteria }
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            range = $address
            filter = $filterInfo
            note = 'Preview only. Re-run with dry_run=false to apply the AutoFilter.'
        }
    }
    $backup = Backup-Workbook $wb 'filter'
    try {
        $rng.AutoFilter($field, $criteria) | Out-Null
    } catch {
        Fail 'FILTER_FAILED' ('Could not apply AutoFilter: ' + $_.Exception.Message)
    }
    $visible = New-Object System.Collections.ArrayList
    $scan = [Math]::Min([int]$rng.Rows.Count, 200)
    for ($i = 1; $i -le $scan; $i++) {
        $hidden = $false
        try { $hidden = [bool]$rng.Rows.Item($i).Hidden } catch { }
        if (-not $hidden) {
            [void]$visible.Add((Get-CellValue $rng.Cells.Item($i, 1).Value2))
        }
    }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        range = $address
        filter = $filterInfo
        auto_filter_mode = [bool]$ws.AutoFilterMode
        scanned_rows = $scan
        visible_count_in_scan = $visible.Count
        visible_first_column_sample = $visible
        backup = $backup
    }
}

function Invoke-Chart($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    try { $src = $ws.Range([string]$params.source_range) } catch { Fail 'INVALID_RANGE' ('Invalid source_range "' + [string]$params.source_range + '": ' + $_.Exception.Message) }
    try { $anchor = $ws.Range([string]$params.anchor_cell) } catch { Fail 'INVALID_RANGE' ('Invalid anchor_cell "' + [string]$params.anchor_cell + '": ' + $_.Exception.Message) }
    $type = [string]$params.chart_type
    $code = Get-ChartTypeCode $type
    $title = Get-Param $params 'title' $null
    $width = [double](Get-Param $params 'width' 320)
    $height = [double](Get-Param $params 'height' 220)
    $srcAddr = [string]$src.Address($false, $false)
    $anchorAddr = [string]$anchor.Address($false, $false)
    $chartInfo = [ordered]@{
        type = $type
        source_range = $srcAddr
        title = $title
        anchor_cell = $anchorAddr
        width = $width
        height = $height
    }
    if (Test-Param $params 'legend') { $chartInfo['legend'] = [bool]$params.legend }
    if (Test-Param $params 'data_labels') { $chartInfo['data_labels'] = [bool]$params.data_labels }
    if (Test-Param $params 'x_axis_title') { $chartInfo['x_axis_title'] = [string]$params.x_axis_title }
    if (Test-Param $params 'y_axis_title') { $chartInfo['y_axis_title'] = [string]$params.y_axis_title }
    $dry = [bool](Get-Param $params 'dry_run' $true)
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            chart = $chartInfo
            note = 'Preview only. Re-run with dry_run=false to create the chart.'
        }
    }
    $backup = Backup-Workbook $wb 'chart'
    try {
        $left = [double]$anchor.Left + 4
        $top = [double]$anchor.Top + 4
        $co = $ws.ChartObjects().Add($left, $top, $width, $height)
        $co.Chart.SetSourceData($src)
        $co.Chart.ChartType = $code
        Set-ChartTitle $co.Chart $title
        if (Test-Param $params 'legend') { Set-ChartLegend $co.Chart ([bool]$params.legend) }
        if (Test-Param $params 'data_labels') { Set-ChartDataLabels $co.Chart ([bool]$params.data_labels) }
        if (Test-Param $params 'x_axis_title') { Set-ChartAxisTitle $co.Chart 1 ([string]$params.x_axis_title) }
        if (Test-Param $params 'y_axis_title') { Set-ChartAxisTitle $co.Chart 2 ([string]$params.y_axis_title) }
    } catch {
        Fail 'CHART_FAILED' ('Could not create chart: ' + $_.Exception.Message)
    }
    $idx = Get-ChartObjectIndex $ws ([string]$co.Name)
    $actual = Get-ChartInfo $ws $co $idx
    $chartInfo['name'] = [string]$co.Name
    $chartInfo['chart_type'] = $actual.chart_type
    $chartInfo['legend'] = $actual.legend
    $chartInfo['data_labels'] = $actual.data_labels
    $chartInfo['x_axis_title'] = $actual.x_axis_title
    $chartInfo['y_axis_title'] = $actual.y_axis_title
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        chart = $chartInfo
        charts_on_sheet = [int]$ws.ChartObjects().Count
        backup = $backup
    }
}

function Invoke-ListCharts($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $count = [int]$ws.ChartObjects().Count
    $list = New-Object System.Collections.ArrayList
    for ($i = 1; $i -le $count; $i++) {
        $co = $ws.ChartObjects().Item($i)
        [void]$list.Add((Get-ChartInfo $ws $co $i))
    }
    return [ordered]@{
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        count = $count
        charts = $list
    }
}

function Invoke-EditChart($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $co = Find-Chart $ws $params
    $operation = [string](Get-Param $params 'operation' 'update')
    $oldName = [string]$co.Name
    $idx = Get-ChartObjectIndex $ws $oldName
    $before = Get-ChartInfo $ws $co $idx
    $changes = [ordered]@{}
    foreach ($k in @('chart_type', 'source_range', 'title', 'legend', 'data_labels', 'x_axis_title', 'y_axis_title', 'anchor_cell', 'width', 'height')) {
        if (Test-Param $params $k) { $changes[$k] = $params.$k }
    }
    $dry = [bool](Get-Param $params 'dry_run' $true)
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            operation = $operation
            chart = $before
            changes = $changes
            note = 'Preview only. Re-run with dry_run=false to edit or delete the chart.'
        }
    }
    $backup = Backup-Workbook $wb 'chart_edit'
    if ($operation -eq 'delete') {
        try { [void]$co.Delete() } catch { Fail 'CHART_EDIT_FAILED' ('Could not delete chart: ' + $_.Exception.Message) }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            operation = 'delete'
            deleted_chart = $oldName
            charts_on_sheet = [int]$ws.ChartObjects().Count
            backup = $backup
        }
    }
    try {
        $ch = $co.Chart
        if (Test-Param $params 'chart_type') { $ch.ChartType = (Get-ChartTypeCode ([string]$params.chart_type)) }
        if (Test-Param $params 'source_range') {
            try { $src = $ws.Range([string]$params.source_range) } catch { Fail 'INVALID_RANGE' ('Invalid source_range "' + [string]$params.source_range + '": ' + $_.Exception.Message) }
            $ch.SetSourceData($src)
            $changes['source_range'] = [string]$src.Address($false, $false)
        }
        if (Test-Param $params 'title') { Set-ChartTitle $ch ([string]$params.title) }
        if (Test-Param $params 'legend') { Set-ChartLegend $ch ([bool]$params.legend) }
        if (Test-Param $params 'data_labels') { Set-ChartDataLabels $ch ([bool]$params.data_labels) }
        if (Test-Param $params 'x_axis_title') { Set-ChartAxisTitle $ch 1 ([string]$params.x_axis_title) }
        if (Test-Param $params 'y_axis_title') { Set-ChartAxisTitle $ch 2 ([string]$params.y_axis_title) }
        if (Test-Param $params 'anchor_cell') {
            try { $anchor = $ws.Range([string]$params.anchor_cell) } catch { Fail 'INVALID_RANGE' ('Invalid anchor_cell "' + [string]$params.anchor_cell + '": ' + $_.Exception.Message) }
            $co.Left = [double]$anchor.Left + 4
            $co.Top = [double]$anchor.Top + 4
            $changes['anchor_cell'] = [string]$anchor.Address($false, $false)
        }
        if (Test-Param $params 'width') { $co.Width = [double]$params.width }
        if (Test-Param $params 'height') { $co.Height = [double]$params.height }
    } catch {
        $m = [string]$_.Exception.Message
        if ($m -match '^@@[A-Z_]+@@') { throw }
        Fail 'CHART_EDIT_FAILED' ('Could not edit chart: ' + $m + '. The chart may have been changed partially; backup: ' + $backup)
    }
    $after = Get-ChartInfo $ws $co $idx
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        operation = 'update'
        chart = $after
        changes = $changes
        backup = $backup
    }
}

function Invoke-SaveWorkbook($params) {
    $wb = Get-Workbook $params
    $path = Get-Param $params 'path' $null
    $overwrite = [bool](Get-Param $params 'overwrite' $false)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $full = ''
    try { $full = [string]$wb.FullName } catch { }
    if ($dry) {
        if ($path) {
            return [ordered]@{
                dryRun = $true
                applied = $false
                workbook = [string]$wb.Name
                mode = 'save_as'
                path = [string]$path
                overwrite = $overwrite
                note = 'Preview only. Re-run with dry_run=false to save.'
            }
        }
        if (-not $full) { Fail 'PATH_REQUIRED' 'Workbook is unsaved; provide path ending in .xlsx to save it.' }
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            mode = 'save'
            path = $full
            note = 'Preview only. Re-run with dry_run=false to save.'
        }
    }
    if ($path) {
        $p = [string]$path
        if (Test-Path -LiteralPath $p -PathType Container) { Fail 'PATH_IS_DIRECTORY' ('Target is a directory: ' + $p) }
        if ((Test-Path -LiteralPath $p) -and (-not $overwrite)) { Fail 'FILE_EXISTS' ('Refusing to overwrite existing file: ' + $p) }
        $parent = Split-Path -Parent $p
        if ($parent -and (-not (Test-Path -LiteralPath $parent))) { [void](New-Item -ItemType Directory -Force -Path $parent) }
        $backup = Backup-Workbook $wb 'save'
        try { $wb.SaveAs($p, 51) } catch { Fail 'SAVE_FAILED' ('Save failed: ' + $_.Exception.Message) }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = [string]$wb.Name
            path = [string]$wb.FullName
            backup = $backup
            note = 'Saved as .xlsx (xlOpenXMLWorkbook).'
        }
    }
    if (-not $full) { Fail 'PATH_REQUIRED' 'Workbook is unsaved; provide path ending in .xlsx to save it.' }
    $backup = Backup-Workbook $wb 'save'
    try { $wb.Save() } catch { Fail 'SAVE_FAILED' ('Save failed: ' + $_.Exception.Message) }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        path = [string]$wb.FullName
        backup = $backup
    }
}

function Set-WorksheetPageLayout($ws, $layout) {
    $ps = $ws.PageSetup
    if (Test-Param $layout 'print_area') { $ps.PrintArea = [string]$layout.print_area }
    if (Test-Param $layout 'print_title_rows') {
        $parts = ([string]$layout.print_title_rows) -split ':'
        $ps.PrintTitleRows = '$' + $parts[0] + ':$' + $parts[1]
    }
    if (Test-Param $layout 'print_title_columns') {
        $parts = ([string]$layout.print_title_columns) -split ':'
        $ps.PrintTitleColumns = '$' + $parts[0] + ':$' + $parts[1]
    }
    if (Test-Param $layout 'paper_size') {
        $paperMap = @{ A4 = 9; A3 = 8; A5 = 11; Letter = 1; Legal = 5 }
        $ps.PaperSize = $paperMap[[string]$layout.paper_size]
    }
    if (Test-Param $layout 'orientation') {
        $ps.Orientation = 1
        if ([string]$layout.orientation -eq 'landscape') { $ps.Orientation = 2 }
    }
    if (Test-Param $layout 'margins') {
        $m = $layout.margins
        $factor = 72.0 / 2.54
        if (Test-Param $m 'top') { $ps.TopMargin = [double]$m.top * $factor }
        if (Test-Param $m 'bottom') { $ps.BottomMargin = [double]$m.bottom * $factor }
        if (Test-Param $m 'left') { $ps.LeftMargin = [double]$m.left * $factor }
        if (Test-Param $m 'right') { $ps.RightMargin = [double]$m.right * $factor }
        if (Test-Param $m 'header') { $ps.HeaderMargin = [double]$m.header * $factor }
        if (Test-Param $m 'footer') { $ps.FooterMargin = [double]$m.footer * $factor }
    }
    if (Test-Param $layout 'zoom') { $ps.Zoom = [int]$layout.zoom }
    if ((Test-Param $layout 'fit_to_width') -or (Test-Param $layout 'fit_to_height')) {
        $ps.Zoom = $false
        if (Test-Param $layout 'fit_to_width') { $ps.FitToPagesWide = [int]$layout.fit_to_width }
        else { $ps.FitToPagesWide = $false }
        if (Test-Param $layout 'fit_to_height') { $ps.FitToPagesTall = [int]$layout.fit_to_height }
        else { $ps.FitToPagesTall = $false }
    }
    if (Test-Param $layout 'center_horizontally') { $ps.CenterHorizontally = [bool]$layout.center_horizontally }
    if (Test-Param $layout 'center_vertically') { $ps.CenterVertically = [bool]$layout.center_vertically }
    if (Test-Param $layout 'print_gridlines') { $ps.PrintGridlines = [bool]$layout.print_gridlines }
    if (Test-Param $layout 'print_headings') { $ps.PrintHeadings = [bool]$layout.print_headings }
    if (Test-Param $layout 'row_page_breaks') {
        $ws.ResetAllPageBreaks()
        foreach ($r in $layout.row_page_breaks) {
            $ws.Rows.Item([int]$r).PageBreak = -4135
        }
    }
}

function Get-WorksheetPageLayout($ws) {
    $ps = $ws.PageSetup
    $info = [ordered]@{}
    try { $info['print_area'] = [string]$ps.PrintArea } catch { }
    try { $info['print_title_rows'] = [string]$ps.PrintTitleRows } catch { }
    try { $info['print_title_columns'] = [string]$ps.PrintTitleColumns } catch { }
    try { $info['paper_size'] = [int]$ps.PaperSize } catch { }
    try { $info['orientation'] = [int]$ps.Orientation } catch { }
    try { $info['zoom'] = $ps.Zoom } catch { }
    try { $info['fit_to_pages_wide'] = $ps.FitToPagesWide } catch { }
    try { $info['fit_to_pages_tall'] = $ps.FitToPagesTall } catch { }
    try { $info['center_horizontally'] = [bool]$ps.CenterHorizontally } catch { }
    try { $info['center_vertically'] = [bool]$ps.CenterVertically } catch { }
    try { $info['print_gridlines'] = [bool]$ps.PrintGridlines } catch { }
    try { $info['print_headings'] = [bool]$ps.PrintHeadings } catch { }
    try { $info['top_margin_pt'] = [Math]::Round([double]$ps.TopMargin, 2) } catch { }
    try { $info['left_margin_pt'] = [Math]::Round([double]$ps.LeftMargin, 2) } catch { }
    return $info
}

function Invoke-ExportPdf($params) {
    $wb = Get-Workbook $params
    $sheetName = Get-Param $params 'sheet' $null
    $ws = $null
    if ($sheetName) { $ws = Get-Sheet $wb $params }
    $out = [string]$params.output_path
    $overwrite = [bool](Get-Param $params 'overwrite' $false)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $layout = Get-Param $params 'layout' $null
    $hasLayout = ($null -ne $layout)
    $scope = 'workbook'
    if ($null -ne $ws) { $scope = 'sheet' }
    $sheetOut = $sheetName
    if ($sheetOut) { $sheetOut = [string]$ws.Name }
    if ($dry) {
        $exists = Test-Path -LiteralPath $out
        $preview = [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = $sheetOut
            scope = $scope
            output_path = $out
            exists = $exists
            overwrite = $overwrite
            note = 'Preview only. Re-run with dry_run=false to export the PDF.'
        }
        if ($hasLayout) {
            $preview['layout'] = $layout
            $preview['note'] = 'Preview only. Re-run with dry_run=false to apply the page layout and export the PDF.'
        }
        return $preview
    }
    if (Test-Path -LiteralPath $out -PathType Container) { Fail 'PATH_IS_DIRECTORY' ('Target is a directory: ' + $out) }
    if ((Test-Path -LiteralPath $out) -and (-not $overwrite)) { Fail 'FILE_EXISTS' ('Refusing to overwrite existing file: ' + $out) }
    $parent = Split-Path -Parent $out
    if ($parent -and (-not (Test-Path -LiteralPath $parent))) { [void](New-Item -ItemType Directory -Force -Path $parent) }
    $backup = $null
    if ($hasLayout) {
        $backup = Backup-Workbook $wb 'pdf_layout'
        $targets = @()
        if ($null -ne $ws) {
            $targets = @($ws)
        } else {
            for ($i = 1; $i -le [int]$wb.Worksheets.Count; $i++) { $targets += $wb.Worksheets.Item($i) }
        }
        try {
            foreach ($targetWs in $targets) { Set-WorksheetPageLayout $targetWs $layout }
        } catch {
            Fail 'PDF_LAYOUT_FAILED' ('Could not apply print layout (backup: ' + $backup + '): ' + $_.Exception.Message)
        }
    }
    try {
        if ($null -ne $ws) { $ws.ExportAsFixedFormat(0, $out) }
        else { $wb.ExportAsFixedFormat(0, $out) }
    } catch {
        $suffix = ''
        if ($backup) { $suffix = ' (backup: ' + $backup + ')' }
        Fail 'EXPORT_FAILED' ('PDF export failed' + $suffix + ': ' + $_.Exception.Message)
    }
    if (-not (Test-Path -LiteralPath $out)) { Fail 'EXPORT_FAILED' 'PDF export did not produce a file.' }
    $len = (Get-Item -LiteralPath $out).Length
    $result = [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = $sheetOut
        scope = $scope
        output_path = $out
        bytes = [long]$len
    }
    if ($backup) {
        $result['backup'] = $backup
        $names = New-Object System.Collections.ArrayList
        foreach ($targetWs in $targets) { [void]$names.Add([string]$targetWs.Name) }
        $result['layout_applied_to'] = $names
        try { $result['page_setup'] = (Get-WorksheetPageLayout $targets[0]) } catch { }
        $result['note'] = 'Page setup was applied and saved to the workbook copy in memory. Call wps_review_pdf on output_path to inspect the rendered pages.'
    }
    return $result
}

function Invoke-OpenWorkbook($params) {
    $path = [string]$params.path
    $readOnly = [bool](Get-Param $params 'read_only' $false)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { Fail 'FILE_NOT_FOUND' ('Workbook file not found: ' + $path) }
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            path = $path
            read_only = $readOnly
            note = 'Preview only. Re-run with dry_run=false to open the workbook in WPS.'
        }
    }
    $app = Get-App
    $existing = $null
    $wc = [int]$app.Workbooks.Count
    for ($i = 1; $i -le $wc; $i++) {
        try {
            $cand = $app.Workbooks.Item($i)
            if ([string]$cand.FullName -ieq $path) { $existing = $cand; break }
        } catch { }
    }
    if ($null -ne $existing) {
        $ro = $false
        try { $ro = [bool]$existing.ReadOnly } catch { }
        return [ordered]@{
            dryRun = $false
            applied = $false
            already_open = $true
            workbook = [string]$existing.Name
            path = [string]$existing.FullName
            read_only = $ro
            sheets = (Get-SheetNames $existing)
            note = 'Workbook was already open in this WPS instance; returned the existing handle.'
        }
    }
    $oldSec = $null
    $secOk = $false
    try { $oldSec = $app.AutomationSecurity; $app.AutomationSecurity = 3; $secOk = $true } catch { }
    $wb = $null
    try {
        $wb = $app.Workbooks.Open($path, 0, $readOnly)
    } catch {
        Fail 'OPEN_FAILED' ('Could not open workbook in WPS: ' + $_.Exception.Message + '. If the file is encrypted or its format is not supported by WPS, open it manually or repair the file first.')
    } finally {
        if ($secOk) { try { $app.AutomationSecurity = $oldSec } catch { } }
    }
    return [ordered]@{
        dryRun = $false
        applied = $true
        already_open = $false
        workbook = [string]$wb.Name
        path = [string]$wb.FullName
        read_only = [bool]$wb.ReadOnly
        sheets = (Get-SheetNames $wb)
    }
}

function Invoke-CloseWorkbook($params) {
    $wb = Get-Workbook $params
    $save = [bool](Get-Param $params 'save' $false)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $name = [string]$wb.Name
    $full = ''
    try { $full = [string]$wb.FullName } catch { }
    $saved = $false
    try { $saved = [bool]$wb.Saved } catch { }
    $ro = $false
    try { $ro = [bool]$wb.ReadOnly } catch { }
    $preview = [ordered]@{
        dryRun = $true
        applied = $false
        workbook = $name
        path = $full
        save = $save
        saved = $saved
        read_only = $ro
        note = 'Preview only. Re-run with dry_run=false to close the workbook in WPS. save=false discards unsaved changes in memory.'
    }
    if ($dry) { return $preview }
    if ($save -and (-not $full)) {
        Fail 'PATH_REQUIRED' 'Workbook has no file path yet. Save it with wps_save_workbook (provide path) before closing with save=true.'
    }
    if ($save -and $ro) {
        Fail 'READ_ONLY' 'Workbook is open read-only and cannot be saved. Close it with save=false.'
    }
    $backup = $null
    if ($save) {
        $backup = Backup-Workbook $wb 'close'
        try { [void]$wb.Save() } catch { Fail 'SAVE_FAILED' ('Save before close failed (backup: ' + $backup + '): ' + $_.Exception.Message) }
    }
    try { [void]$wb.Close($false) } catch { Fail 'CLOSE_FAILED' ('Could not close workbook: ' + $_.Exception.Message) }
    $remaining = New-Object System.Collections.ArrayList
    $app = Get-App
    $wc = [int]$app.Workbooks.Count
    for ($i = 1; $i -le $wc; $i++) {
        try { [void]$remaining.Add([string]$app.Workbooks.Item($i).Name) } catch { }
    }
    $result = [ordered]@{
        dryRun = $false
        applied = $true
        workbook = $name
        saved = $save
        saved_before_close = $saved
        remaining_workbooks = $remaining
    }
    if ($backup) { $result['backup'] = $backup }
    return $result
}

function Invoke-InsertDelete($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $op = [string]$params.operation
    $index = [int]$params.index
    $count = [int](Get-Param $params 'count' 1)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $target = 'rows'
    if ($op -eq 'insert_columns' -or $op -eq 'delete_columns') { $target = 'columns' }
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            operation = $op
            target = $target
            index = $index
            count = $count
            note = 'Preview only. Re-run with dry_run=false to change the worksheet structure.'
        }
    }
    $backup = Backup-Workbook $wb 'structure'
    try {
        for ($i = 0; $i -lt $count; $i++) {
            if ($op -eq 'insert_rows') { $ws.Rows.Item($index).EntireRow.Insert() | Out-Null }
            elseif ($op -eq 'delete_rows') { $ws.Rows.Item($index).EntireRow.Delete() | Out-Null }
            elseif ($op -eq 'insert_columns') { $ws.Columns.Item($index).EntireColumn.Insert() | Out-Null }
            elseif ($op -eq 'delete_columns') { $ws.Columns.Item($index).EntireColumn.Delete() | Out-Null }
        }
    } catch {
        Fail 'STRUCTURE_FAILED' ('Could not ' + $op + ' at ' + $target + ' ' + [string]$index + ' (backup: ' + $backup + '): ' + $_.Exception.Message)
    }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        operation = $op
        target = $target
        index = $index
        count = $count
        backup = $backup
    }
}

function Invoke-MergeCells($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $rng = Get-RangeOrFail $ws $params 'range' 'INVALID_RANGE'
    $merge = [bool](Get-Param $params 'merge' $true)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $addr = [string]$rng.Address($false, $false)
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            range = $addr
            merge = $merge
            note = 'Preview only. Re-run with dry_run=false to merge or unmerge the range.'
        }
    }
    $backup = Backup-Workbook $wb 'merge'
    try {
        if ($merge) { [void]$rng.Merge() } else { [void]$rng.UnMerge() }
    } catch {
        Fail 'MERGE_FAILED' ('Could not ' + $(if ($merge) { 'merge' } else { 'unmerge' }) + ' ' + $addr + ' (backup: ' + $backup + '): ' + $_.Exception.Message)
    }
    $merged = $false
    try { $merged = [bool]$rng.MergeCells } catch { }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        range = $addr
        merge = $merge
        merged = $merged
        backup = $backup
    }
}

function Invoke-FreezePanes($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $app = Get-App
    $rows = [int](Get-Param $params 'rows' 0)
    $cols = [int](Get-Param $params 'columns' 0)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            rows = $rows
            columns = $cols
            note = 'Preview only. Re-run with dry_run=false to freeze panes (rows=0 and columns=0 unfreezes).'
        }
    }
    $backup = Backup-Workbook $wb 'freeze'
    $win = $null
    try {
        [void]$ws.Activate()
        $win = $app.ActiveWindow
        if ($null -eq $win) { throw 'WPS did not expose an active window for this workbook (the instance may be running without a window).' }
        $win.FreezePanes = $false
        if ($rows -eq 0 -and $cols -eq 0) {
            $win.SplitRow = 0
            $win.SplitColumn = 0
        } else {
            $win.SplitRow = $rows
            $win.SplitColumn = $cols
            $win.FreezePanes = $true
        }
    } catch {
        $m = [string]$_.Exception.Message
        Fail 'FREEZE_FAILED' ('Could not change freeze panes (backup: ' + $backup + '): ' + $m)
    }
    $frozen = $false
    $sr = 0
    $sc = 0
    try {
        $frozen = [bool]$win.FreezePanes
        $sr = [int]$win.SplitRow
        $sc = [int]$win.SplitColumn
    } catch { }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        rows = $rows
        columns = $cols
        frozen = $frozen
        split_row = $sr
        split_column = $sc
        backup = $backup
    }
}

function Invoke-SortRange($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $rng = Get-RangeOrFail $ws $params 'range' 'INVALID_RANGE'
    $sortBy = [int]$params.sort_by
    $order = [string]$params.order
    $hasHeader = [bool](Get-Param $params 'has_header' $true)
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $addr = [string]$rng.Address($false, $false)
    $colCount = [int]$rng.Columns.Count
    if ($sortBy -lt 1 -or $sortBy -gt $colCount) {
        Fail 'INVALID_ARGUMENT' ('sort_by ' + [string]$sortBy + ' is outside the range width ' + [string]$addr + ' (' + [string]$colCount + ' columns).')
    }
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            range = $addr
            sort_by = $sortBy
            order = $order
            has_header = $hasHeader
            note = 'Preview only. Re-run with dry_run=false to sort the range.'
        }
    }
    $backup = Backup-Workbook $wb 'sort'
    try {
        $key = $rng.Columns.Item($sortBy)
        $orderCode = 1
        if ($order -eq 'desc') { $orderCode = 2 }
        $headerCode = 2
        if ($hasHeader) { $headerCode = 1 }
        $sort = $ws.Sort
        $sort.SortFields.Clear()
        [void]$sort.SortFields.Add($key, 0, $orderCode)
        $sort.SetRange($rng)
        $sort.Header = $headerCode
        $sort.MatchCase = $false
        $sort.Apply()
    } catch {
        Fail 'SORT_FAILED' ('Could not sort ' + $addr + ' (backup: ' + $backup + '): ' + $_.Exception.Message)
    }
    $firstKey = $null
    try {
        $firstRow = 1
        if ($hasHeader) { $firstRow = 2 }
        if ([int]$rng.Rows.Count -ge $firstRow) { $firstKey = $rng.Cells.Item($firstRow, $sortBy).Value2 }
    } catch { }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        range = $addr
        sort_by = $sortBy
        order = $order
        has_header = $hasHeader
        first_sorted_key = $firstKey
        backup = $backup
    }
}

function Invoke-Autofit($params) {
    $wb = Get-Workbook $params
    $ws = Get-Sheet $wb $params
    $target = [string](Get-Param $params 'target' 'columns')
    $rangeSpec = Get-Param $params 'range' $null
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $rng = $null
    if ($rangeSpec) { $rng = Get-RangeOrFail $ws $params 'range' 'INVALID_RANGE' }
    else { $rng = $ws.UsedRange }
    $addr = [string]$rng.Address($false, $false)
    if ($dry) {
        return [ordered]@{
            dryRun = $true
            applied = $false
            workbook = [string]$wb.Name
            sheet = [string]$ws.Name
            range = $addr
            target = $target
            note = 'Preview only. Re-run with dry_run=false to autofit the range.'
        }
    }
    $backup = Backup-Workbook $wb 'autofit'
    try {
        if ($target -eq 'columns' -or $target -eq 'all') { $rng.Columns.AutoFit() | Out-Null }
        if ($target -eq 'rows' -or $target -eq 'all') { $rng.Rows.AutoFit() | Out-Null }
    } catch {
        Fail 'AUTOFIT_FAILED' ('Autofit failed on ' + $addr + ' (backup: ' + $backup + '): ' + $_.Exception.Message)
    }
    $widths = New-Object System.Collections.ArrayList
    for ($c = 1; $c -le [int]$rng.Columns.Count; $c++) {
        try { [void]$widths.Add([Math]::Round([double]$rng.Columns.Item($c).ColumnWidth, 2)) } catch { [void]$widths.Add($null) }
    }
    return [ordered]@{
        dryRun = $false
        applied = $true
        workbook = [string]$wb.Name
        sheet = [string]$ws.Name
        range = $addr
        target = $target
        column_widths = $widths
        backup = $backup
    }
}

function Invoke-ManageSheets($params) {
    $wb = Get-Workbook $params
    $op = [string]$params.operation
    $dry = [bool](Get-Param $params 'dry_run' $true)
    $count = [int]$wb.Worksheets.Count
    $wbName = [string]$wb.Name
    $newName = Get-Param $params 'new_name' $null
    $hasPos = Test-Param $params 'position'
    $pos = 0
    if ($hasPos) { $pos = [int]$params.position }
    if ($op -eq 'add') {
        if ($newName -and (Test-SheetNameTaken $wb ([string]$newName) 0)) {
            Fail 'SHEET_EXISTS' ("A worksheet named '" + [string]$newName + "' already exists.")
        }
        if ($dry) {
            return [ordered]@{
                dryRun = $true
                applied = $false
                workbook = $wbName
                operation = 'add'
                new_name = $newName
                position = $count + 1
                sheets = (Get-SheetNames $wb)
                note = 'Preview only. Re-run with dry_run=false to add the worksheet.'
            }
        }
        $backup = Backup-Workbook $wb 'sheets'
        try {
            $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($count))
            if ($newName) { $ws.Name = [string]$newName }
        } catch {
            Fail 'SHEETS_FAILED' ('Could not add worksheet (backup: ' + $backup + '): ' + $_.Exception.Message)
        }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = $wbName
            operation = 'add'
            sheet = [string]$ws.Name
            position = (Get-SheetIndex $wb $ws)
            sheets = (Get-SheetNames $wb)
            backup = $backup
        }
    }
    $ws = Get-Sheet $wb $params
    $curName = [string]$ws.Name
    $curIdx = Get-SheetIndex $wb $ws
    if ($op -eq 'rename') {
        if (Test-SheetNameTaken $wb ([string]$newName) $curIdx) {
            Fail 'SHEET_EXISTS' ("A worksheet named '" + [string]$newName + "' already exists.")
        }
        if ($dry) {
            return [ordered]@{
                dryRun = $true
                applied = $false
                workbook = $wbName
                operation = 'rename'
                sheet = $curName
                new_name = [string]$newName
                note = 'Preview only. Re-run with dry_run=false to rename the worksheet.'
            }
        }
        $backup = Backup-Workbook $wb 'sheets'
        try { $ws.Name = [string]$newName } catch { Fail 'SHEETS_FAILED' ('Could not rename worksheet (backup: ' + $backup + '): ' + $_.Exception.Message) }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = $wbName
            operation = 'rename'
            sheet = [string]$ws.Name
            previous_name = $curName
            sheets = (Get-SheetNames $wb)
            backup = $backup
        }
    }
    if ($op -eq 'duplicate') {
        if ($newName -and (Test-SheetNameTaken $wb ([string]$newName) 0)) {
            Fail 'SHEET_EXISTS' ("A worksheet named '" + [string]$newName + "' already exists.")
        }
        if ($dry) {
            return [ordered]@{
                dryRun = $true
                applied = $false
                workbook = $wbName
                operation = 'duplicate'
                sheet = $curName
                new_name = $newName
                position = $curIdx + 1
                note = 'Preview only. Re-run with dry_run=false to duplicate the worksheet.'
            }
        }
        $backup = Backup-Workbook $wb 'sheets'
        try {
            $ws.Copy([Type]::Missing, $ws) | Out-Null
            $newWs = $wb.Worksheets.Item($curIdx + 1)
            if ($newName) { $newWs.Name = [string]$newName }
        } catch {
            Fail 'SHEETS_FAILED' ('Could not duplicate worksheet (backup: ' + $backup + '): ' + $_.Exception.Message)
        }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = $wbName
            operation = 'duplicate'
            sheet = $curName
            new_sheet = [string]$newWs.Name
            position = (Get-SheetIndex $wb $newWs)
            sheets = (Get-SheetNames $wb)
            backup = $backup
        }
    }
    if ($op -eq 'delete') {
        if ($count -le 1) { Fail 'LAST_SHEET' 'Cannot delete the only worksheet in the workbook.' }
        if ($dry) {
            return [ordered]@{
                dryRun = $true
                applied = $false
                workbook = $wbName
                operation = 'delete'
                sheet = $curName
                note = 'Preview only. Re-run with dry_run=false to delete the worksheet.'
            }
        }
        $backup = Backup-Workbook $wb 'sheets'
        try { [void]$ws.Delete() } catch { Fail 'SHEETS_FAILED' ('Could not delete worksheet (backup: ' + $backup + '): ' + $_.Exception.Message) }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = $wbName
            operation = 'delete'
            deleted_sheet = $curName
            sheets = (Get-SheetNames $wb)
            backup = $backup
        }
    }
    if ($op -eq 'move') {
        if ($pos -lt 1 -or $pos -gt $count) {
            Fail 'INVALID_ARGUMENT' ('position must be between 1 and ' + [string]$count + ' (the number of worksheets).')
        }
        if ($dry) {
            return [ordered]@{
                dryRun = $true
                applied = $false
                workbook = $wbName
                operation = 'move'
                sheet = $curName
                from_position = $curIdx
                to_position = $pos
                note = 'Preview only. Re-run with dry_run=false to move the worksheet.'
            }
        }
        $backup = Backup-Workbook $wb 'sheets'
        try {
            if ($pos -lt $curIdx) {
                $before = $wb.Worksheets.Item($pos)
                $ws.Move($before, [Type]::Missing) | Out-Null
            } elseif ($pos -gt $curIdx) {
                $after = $wb.Worksheets.Item($pos)
                $ws.Move([Type]::Missing, $after) | Out-Null
            }
        } catch {
            Fail 'SHEETS_FAILED' ('Could not move worksheet (backup: ' + $backup + '): ' + $_.Exception.Message)
        }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = $wbName
            operation = 'move'
            sheet = $curName
            from_position = $curIdx
            to_position = (Get-SheetIndex $wb $ws)
            sheets = (Get-SheetNames $wb)
            backup = $backup
        }
    }
    if ($op -eq 'hide' -or $op -eq 'unhide') {
        $wantVisible = ($op -eq 'unhide')
        if (-not $wantVisible) {
            $visibleCount = 0
            for ($i = 1; $i -le $count; $i++) {
                try { if ([int]$wb.Worksheets.Item($i).Visible -ne 0) { $visibleCount++ } } catch { $visibleCount++ }
            }
            $curVisible = $true
            try { $curVisible = ([int]$ws.Visible -ne 0) } catch { }
            if ($curVisible -and ($visibleCount -le 1)) {
                Fail 'LAST_VISIBLE_SHEET' 'Cannot hide the only visible worksheet in the workbook.'
            }
        }
        if ($dry) {
            return [ordered]@{
                dryRun = $true
                applied = $false
                workbook = $wbName
                operation = $op
                sheet = $curName
                visible = $wantVisible
                note = 'Preview only. Re-run with dry_run=false to change worksheet visibility.'
            }
        }
        $backup = Backup-Workbook $wb 'sheets'
        try {
            if ($wantVisible) { $ws.Visible = -1 } else { $ws.Visible = 0 }
        } catch {
            Fail 'SHEETS_FAILED' ('Could not change worksheet visibility (backup: ' + $backup + '): ' + $_.Exception.Message)
        }
        $actualVisible = $false
        try { $actualVisible = ([int]$ws.Visible -ne 0) } catch { }
        return [ordered]@{
            dryRun = $false
            applied = $true
            workbook = $wbName
            operation = $op
            sheet = $curName
            visible = $actualVisible
            sheets = (Get-SheetNames $wb)
            backup = $backup
        }
    }
    Fail 'UNKNOWN_OPERATION' ('Unknown sheets operation: ' + $op)
}

function Invoke-Action([string]$action, $params) {
    switch ($action) {
        'status' { return Invoke-Status }
        'new_workbook' { return Invoke-NewWorkbook $params }
        'read_range' { return Invoke-ReadRange $params }
        'write_range' { return Invoke-WriteRange $params }
        'format_range' { return Invoke-FormatRange $params }
        'filter_range' { return Invoke-FilterRange $params }
        'chart' { return Invoke-Chart $params }
        'list_charts' { return Invoke-ListCharts $params }
        'edit_chart' { return Invoke-EditChart $params }
        'save_workbook' { return Invoke-SaveWorkbook $params }
        'export_pdf' { return Invoke-ExportPdf $params }
        'open_workbook' { return Invoke-OpenWorkbook $params }
        'close_workbook' { return Invoke-CloseWorkbook $params }
        'insert_delete' { return Invoke-InsertDelete $params }
        'merge_cells' { return Invoke-MergeCells $params }
        'freeze_panes' { return Invoke-FreezePanes $params }
        'sort_range' { return Invoke-SortRange $params }
        'autofit' { return Invoke-Autofit $params }
        'manage_sheets' { return Invoke-ManageSheets $params }
        default { Fail 'UNKNOWN_ACTION' ('Unknown bridge action: ' + $action) }
    }
}

function Cleanup {
    if ($null -eq $script:App) { return }
    if ($script:Owned) {
        try { $script:App.DisplayAlerts = $false } catch { }
        try { $script:App.Workbooks.Close() } catch { }
        try { $script:App.Quit() } catch { }
    }
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:App) } catch { }
    $script:App = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$running = $true
while ($running) {
    $line = [Console]::In.ReadLine()
    if ($null -eq $line) { break }
    if ($line.Trim() -eq '') { continue }
    $req = $null
    try {
        $req = $line | ConvertFrom-Json
    } catch {
        Send-Response $null $false $null 'BAD_REQUEST' ('Could not parse JSON request: ' + $_.Exception.Message)
        continue
    }
    if ($req.action -eq 'shutdown') {
        Cleanup
        Send-Response $req.id $true ([ordered]@{ bye = $true }) $null $null
        $running = $false
        break
    }
    try {
        $result = Invoke-Action ([string]$req.action) $req.params
        Send-Response $req.id $true $result $null $null
    } catch {
        $msg = [string]$_.Exception.Message
        $code = 'WPS_ERROR'
        if ($msg -match '^@@([A-Z_]+)@@([\s\S]*)$') {
            $code = $Matches[1]
            $msg = $Matches[2]
        }
        if ($env:DESKCAP_DEBUG -eq '1') {
            try {
                $where = ''
                if ($_.InvocationInfo -and $_.InvocationInfo.ScriptLineNumber) { $where = ' [line ' + $_.InvocationInfo.ScriptLineNumber + ': ' + ([string]$_.InvocationInfo.Line).Trim() + ']' }
                $msg = $msg + $where
            } catch { }
        }
        Send-Response $req.id $false $null $code $msg
    }
}
try { Cleanup } catch { }
