@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "BCP_AGGREGATE_BAT=%~f0"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -NonInteractive -STA -Command "$ErrorActionPreference='Stop'; $body=Get-Content -LiteralPath $env:BCP_AGGREGATE_BAT -Raw -Encoding UTF8; $parts=$body -split '(?m)^:AGGREGATE_SCRIPT\r?$',2; if($parts.Count -ne 2){throw 'Invalid batch file.'}; & ([ScriptBlock]::Create($parts[1]))"
exit /b %errorlevel%

:AGGREGATE_SCRIPT
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression.FileSystem

$title = '集計用Excel'
$sheetName = '集計'
$headers = ('送信日時|拠点|依頼者|依頼No.|組織|CA名|出社状況|' +
    '代理CA1|代理CA2|代理CA3|代理CA4|代理CA5|代理CA6|代理CA7|代理CA8|' +
    'オプション|メールメモ|処理日時|期日または面接日程|タイプ|RequestID|対応状況|対応者|備考').Split('|')

function Show-Notice([string]$message, [System.Windows.Forms.MessageBoxIcon]$icon = 'Information') {
    [void][System.Windows.Forms.MessageBox]::Show($message, $title, 'OK', $icon)
}

function Assert-WorkbookPackage([string]$path) {
    # AutomationSecurity does not disable Excel 4.0 macro sheets.
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $entry = $zip.GetEntry('[Content_Types].xml')
        if ($null -eq $entry) { throw 'Excelのブック形式を確認してください。' }
        $settings = [Xml.XmlReaderSettings]::new()
        $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $settings.CloseInput = $true
        $settings.MaxCharactersInDocument = 1048576
        $reader = [Xml.XmlReader]::Create($entry.Open(), $settings)
        try {
            $isMacroWorkbook = $false
            while ($reader.Read()) {
                if ($reader.NodeType -ne [Xml.XmlNodeType]::Element) { continue }
                $type = $reader.GetAttribute('ContentType')
                if ($type -match '(?:macrosheet|connections|querytable)\+xml$') {
                    throw 'Excel 4.0マクロまたは外部データ接続のあるブックは、このBATでは開けません。'
                }
                if ($type -ieq 'application/vnd.ms-excel.sheet.macroEnabled.main+xml') {
                    $isMacroWorkbook = $true
                }
            }
            if (-not $isMacroWorkbook) { throw '.xlsm形式の集計用Excelを選んでください。' }
        } finally {
            $reader.Dispose()
        }
    } finally {
        $zip.Dispose()
    }
}

function Get-SummarySheet($book) {
    foreach ($sheet in $book.Worksheets) {
        if ($sheet.Name -ceq $sheetName) { return $sheet }
    }
}

function Initialize-SummarySheet($book, $sheet) {
    if ($book.ReadOnly) {
        throw '見出しを設定するには、集計用Excelを書き込み可能な状態にしてください。'
    }
    if ($null -eq $sheet) {
        $sheet = $book.Worksheets.Add()
        $sheet.Name = $sheetName
        for ($i = 0; $i -lt $headers.Length; $i++) {
            $sheet.Cells.Item(1, $i + 1).Value2 = $headers[$i]
        }
    } else {
        $missingHeaders = @()
        for ($i = 22; $i -lt $headers.Length; $i++) {
            $cell = $sheet.Cells.Item(1, $i + 1)
            if ([string]$cell.Value2 -ceq $headers[$i]) { continue }
            if ($null -ne $cell.Value2 -or $cell.HasFormula) {
                throw ('既存の見出しを確認してください。必要な見出しは「' + $headers[$i] + '」です。')
            }
            $missingHeaders += $i
        }
        foreach ($i in $missingHeaders) {
            $sheet.Cells.Item(1, $i + 1).Value2 = $headers[$i]
        }
    }
    if (-not $book.Saved) {
        $book.Save()
        if (-not $book.Saved) { throw '見出しの保存を確認できませんでした。' }
    }
}

function Test-AllRequestsDone([object[,]]$values) {
    $firstRow = $values.GetLowerBound(0)
    $firstColumn = $values.GetLowerBound(1)
    for ($row = $firstRow + 1; $row -le $values.GetUpperBound(0); $row++) {
        for ($column = 0; $column -lt 21; $column++) {
            if (-not [string]::IsNullOrEmpty($values[$row, ($firstColumn + $column)])) {
                $status = [string]$values[$row, ($firstColumn + 21)]
                if (-not [string]::Equals($status, '済', [StringComparison]::Ordinal)) { return $false }
                break
            }
        }
    }
    return $true
}

function Get-LogFolder([string]$bookPath, [DateTimeOffset]$now) {
    $folder = [IO.Path]::Combine([IO.Path]::GetDirectoryName($bookPath), '書き込み用')
    if (-not [IO.Directory]::Exists($folder)) { throw '書き込み用フォルダが見つかりません。' }
    $dateFolder = 'ログ' + $now.ToString('yyMMdd', [Globalization.CultureInfo]::InvariantCulture)
    foreach ($name in @('OLD', $dateFolder)) {
        if ([IO.File]::GetAttributes($folder) -band [IO.FileAttributes]::ReparsePoint) {
            throw 'ログの保存先フォルダを確認してください。'
        }
        $folder = [IO.Path]::Combine($folder, $name)
        [void][IO.Directory]::CreateDirectory($folder)
    }
    if ([IO.File]::GetAttributes($folder) -band [IO.FileAttributes]::ReparsePoint) {
        throw 'ログの保存先フォルダを確認してください。'
    }
    return $folder
}

$excel = $null
$source = $null
$snapshot = $null
$temporaryPath = $null
try {
    $choice = [System.Windows.Forms.MessageBox]::Show(
        '初回の集計シート準備は「はい」、日次ログの格納は「いいえ」を選んでください。' + [Environment]::NewLine +
        'ログには、選んだブックの保存済みデータを使います。',
        $title, 'YesNoCancel', 'Question', 'Button2'
    )
    if ($choice -eq 'Cancel') { exit 0 }
    $prepare = $choice -eq 'Yes'
    $picker = [System.Windows.Forms.OpenFileDialog]::new()
    try {
        $picker.Title = '集計用Excelを選択'
        $picker.Filter = 'Excel マクロ有効ブック (*.xlsm)|*.xlsm'
        $picker.InitialDirectory = [IO.Path]::GetDirectoryName($env:BCP_AGGREGATE_BAT)
        if ($picker.ShowDialog() -ne 'OK') { exit 0 }
        $bookPath = $picker.FileName
    } finally {
        $picker.Dispose()
    }
    if ([IO.Path]::GetExtension($bookPath) -ine '.xlsm') { throw '.xlsm形式の集計用Excelを選んでください。' }
    Assert-WorkbookPackage $bookPath

    $excel = New-Object -ComObject Excel.Application
    $excel.AutomationSecurity = 3
    $excel.EnableEvents = $false
    $excel.DisplayAlerts = $false
    if (-not $prepare) {
        # Set calculation mode in the dedicated session before opening the source.
        $snapshot = $excel.Workbooks.Add(-4167)
        $excel.Calculation = -4135
    }
    $missing = [Type]::Missing
    # UpdateLinks=0, read-only when exporting, no notification or recent-file entry.
    $source = $excel.Workbooks.Open($bookPath, 0, (-not $prepare), $missing, '', '',
        $true, $missing, $missing, $false, $false, $missing, $false)
    $sheet = Get-SummarySheet $source

    if ($prepare) {
        Initialize-SummarySheet $source $sheet
        Show-Notice '集計シートの準備が完了しました。'
        exit 0
    }
    if ($null -eq $sheet -or $sheet.Range('V1').Value2 -cne $headers[21]) {
        throw '集計シートまたはV列の見出し「対応状況」を確認してください。'
    }
    # Find the last request row; formatting and W/X-only notes do not define a request.
    $last = $sheet.Range('A:U').Find('*', $sheet.Range('A1'), -4123, 2, 1, 2, $false, $false, $false)
    $lastRow = if ($null -eq $last) { 1 } else { $last.Row }
    $values = $sheet.Range("A1:X$lastRow").Value2
    if (-not (Test-AllRequestsDone $values)) {
        Show-Notice '対応中または未対応の案件があるため、ログ格納できません。' 'Warning'
        exit 1
    }

    # Preserve text as text, including strings that Excel might otherwise evaluate.
    for ($row = $values.GetLowerBound(0); $row -le $values.GetUpperBound(0); $row++) {
        for ($column = $values.GetLowerBound(1); $column -le $values.GetUpperBound(1); $column++) {
            $value = $values[$row, $column]
            if ($value -is [string] -and $value.Length -gt 0) {
                $values[$row, $column] = "'" + $value
            }
        }
    }

    $now = [TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([DateTimeOffset]::UtcNow, 'Tokyo Standard Time')
    $outputSheet = $snapshot.Worksheets.Item(1)
    $outputSheet.Name = $sheetName
    $outputRange = $outputSheet.Range("A1:X$lastRow")
    $outputRange.NumberFormat = '@'
    $outputRange.Value2 = $values
    if ($outputRange.HasFormula -ne $false) { throw 'ログのセルを値として保存できませんでした。' }

    $source.Close($false)
    $source = $null
    $excel.Calculation = -4105
    $folder = Get-LogFolder $bookPath $now
    $stamp = $now.ToString('yyyyMMdd_HHmmss_fff', [Globalization.CultureInfo]::InvariantCulture)
    $logPath = [IO.Path]::Combine($folder, "集計_${stamp}.xlsx")
    $temporaryPath = [IO.Path]::Combine($folder, '.tmp-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
    $snapshot.SaveAs($temporaryPath, 51)
    $snapshot.Close($false)
    $snapshot = $null
    [IO.File]::Move($temporaryPath, $logPath)
    $temporaryPath = $null
    Show-Notice ('ログを格納しました。' + [Environment]::NewLine + $logPath)
    exit 0
} catch {
    Show-Notice $_.Exception.Message 'Error'
    exit 1
} finally {
    if ($null -ne $snapshot) { try { $snapshot.Close($false) } catch {} }
    if ($null -ne $source) { try { $source.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    if ($temporaryPath) { try { [IO.File]::Delete($temporaryPath) } catch {} }
}
