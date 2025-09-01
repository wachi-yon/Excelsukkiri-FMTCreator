// 計算シート作成専用ファイル

/**
 * 計算シート生成関数
 * @returns {Array} PowerShellスクリプト配列
 */
function generateCalcSheet() {
    return [
        '    # 計算シート設定',
        '    Write-Host "Setting up calculation sheet..." -ForegroundColor Yellow',
        '    $sheetCalc = $workbook.Sheets("計算")',
        '    $sheetCalc.Activate()',
        '    $excel.ActiveWindow.DisplayGridlines = $false',
        '    ',
        '    $sheetCalc.Cells.Item(1, 1).Value2 = "🧮 計算シート"',
        '    $sheetCalc.Cells.Item(1, 1).Font.Bold = $true',
        '    $sheetCalc.Cells.Item(1, 1).Font.Size = 16',
        '    ',
        '    $row = 3',
        '    $sheetCalc.Cells.Item($row, 1).Value2 = "📐 計算エリア"',
        '    $sheetCalc.Cells.Item($row, 1).Font.Bold = $true',
        '    $row++',
        '    ',
        '    # 基本計算例',
        '    $sheetCalc.Cells.Item($row, 1).Value2 = "項目"',
        '    $sheetCalc.Cells.Item($row, 2).Value2 = "値"',
        '    $sheetCalc.Cells.Item($row, 3).Value2 = "計算結果"',
        '    $sheetCalc.Range("A" + $row + ":C" + $row).Font.Bold = $true',
        '    $row++',
        '    ',
        '    $sheetCalc.Cells.Item($row, 1).Value2 = "数値1"',
        '    $sheetCalc.Cells.Item($row, 2).Value2 = 100',
        '    $row++',
        '    $sheetCalc.Cells.Item($row, 1).Value2 = "数値2"',
        '    $sheetCalc.Cells.Item($row, 2).Value2 = 200',
        '    $row++',
        '    $sheetCalc.Cells.Item($row, 1).Value2 = "合計"',
        '    $sheetCalc.Cells.Item($row, 3).Formula = "=B5+B6"',
        '    $row++',
        '    $sheetCalc.Cells.Item($row, 1).Value2 = "平均"',
        '    $sheetCalc.Cells.Item($row, 3).Formula = "=(B5+B6)/2"',
        '    $row++',
        '    $sheetCalc.Cells.Item($row, 1).Value2 = "差分"',
        '    $sheetCalc.Cells.Item($row, 3).Formula = "=B6-B5"'
    ];
}