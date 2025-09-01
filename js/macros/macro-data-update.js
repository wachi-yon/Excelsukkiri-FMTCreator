// データ更新マクロ専用ファイル

/**
 * データ更新マクロVBAコード生成関数
 * @returns {string} データ更新マクロVBAコード
 */
function generateDataUpdateMacroVBA() {
    return `
' ==========================================
' データ更新マクロ
' ==========================================

Public Sub データ更新()
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    Dim ws As Worksheet
    Dim csvPath As String
    
    Set ws = ThisWorkbook.Sheets("データ")
    csvPath = ThisWorkbook.Path & "\\..\\data\\data.csv"
    
    ' Check if CSV file exists
    If Dir(csvPath) = "" Then
        MsgBox "CSVファイルが見つかりません: " & csvPath, vbCritical, "ファイルエラー"
        GoTo ErrorHandler
    End If
    
    ' Clear existing data
    ws.Cells.ClearContents
    
    ' Import CSV
    Dim csvWb As Workbook
    Set csvWb = Workbooks.Open(csvPath)
    csvWb.Sheets(1).UsedRange.Copy
    ws.Cells(1, 1).PasteSpecial xlPasteValues
    csvWb.Close SaveChanges:=False
    Application.CutCopyMode = False
    
    ' Format headers
    Dim lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol > 0 Then
        With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
            .Interior.Color = RGB(250, 250, 250)
        End With
    End If
    
    ' Auto-fit columns
    ws.UsedRange.EntireColumn.AutoFit
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "データの更新が完了しました！", vbInformation, "更新完了"
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "エラーが発生しました: " & Err.Description, vbCritical, "エラー"
End Sub`;
}

/**
 * データ更新マクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getDataUpdateMacroDescription() {
    return "CSVファイルからデータを再読み込みします。";
}