// データシート作成専用ファイル

/**
 * データシート生成関数（CSV データをそのまま値でコピー）
 * @returns {Array} PowerShellスクリプト配列
 */
function generateDataSheet() {
    return [
        '    # データシート設定（CSVデータをそのまま値でコピー）',
        '    Write-Host "Setting up data sheet with direct CSV copy..." -ForegroundColor Yellow',
        '    $sheetData = $workbook.Sheets("データ")',
        '    $sheetData.Activate()',
        '    $excel.ActiveWindow.DisplayGridlines = $false',
        '    ',
        '    # CSVデータをそのまま値で展開',
        '    if ($csvData -and $csvData.Count -gt 0) {',
        '        Write-Host "Loading CSV data directly into data sheet..." -ForegroundColor Green',
        '        $startRow = 1',
        '        ',
        '        # CSV元データの列順を保持するため、PSObject.Properties.Nameを使用',
        '        $headers = $csvData[0].PSObject.Properties.Name',
        '        ',
        '        # ヘッダー行を設定（1行目から開始）',
        '        $colIndex = 1',
        '        foreach ($header in $headers) {',
        '            $sheetData.Cells.Item($startRow, $colIndex).Value2 = [string]$header',
        '            $colIndex++',
        '        }',
        '        ',
        '        # データ行を設定（2行目から開始）',
        '        $rowIndex = $startRow + 1',
        '        foreach ($record in $csvData) {',
        '            $colIndex = 1',
        '            foreach ($header in $headers) {',
        '                $value = $record.$header',
        '                if ($value -ne $null -and $value -ne "") {',
        '                    # すべての値を文字列として設定（値のみコピー）',
        '                    $sheetData.Cells.Item($rowIndex, $colIndex).Value2 = [string]$value',
        '                }',
        '                $colIndex++',
        '            }',
        '            $rowIndex++',
        '        }',
        '        ',
        '        Write-Host "Loaded $($csvData.Count) rows into data sheet (values only)" -ForegroundColor Green',
        '        ',
        '    } else {',
        '        Write-Host "No CSV data found, creating empty data sheet..." -ForegroundColor Yellow',
        '        $sheetData.Cells.Item(1, 1).Value2 = "CSVデータがありません"',
        '        $sheetData.Cells.Item(2, 1).Value2 = "data/data.csvにデータを配置してください"',
        '    }'
    ];
}