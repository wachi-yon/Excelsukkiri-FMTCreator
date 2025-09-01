// 各列合計マクロ専用ファイル

/**
 * 各列合計マクロVBAコード生成関数
 * @returns {string} 各列合計マクロVBAコード
 */
function generateColumnsSumMacroVBA() {
    return `
' ==========================================
' 各列合計マクロ
' ==========================================

Public Sub 各列合計()
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.InputBox(Prompt:="セル範囲を選択してください！（例：A1:H1000）" & vbCrLf & "※ 最右列が合計対象の数値列になります", Type:=8)
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub
    If rng.Areas.Count > 1 Then
        MsgBox "複数の離れた範囲は指定できません。1つの矩形範囲を選択してください。", vbExclamation
        Exit Sub
    End If

    Dim nRows As Long, nCols As Long
    nRows = rng.Rows.Count
    nCols = rng.Columns.Count
    If nCols < 2 Or nRows < 1 Then
        MsgBox "少なくとも2列以上の範囲を選択してください。（最後の列は合計対象の数値列）", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' 既存の「各列合計」を削除して新規作成
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("各列合計").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Dim wsOut As Worksheet
    Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsOut.Name = "各列合計"

    ' このシートをアクティブにしてグリッド線OFF（ワークシートごとの表示状態に準拠）
    wsOut.Activate
    ActiveWindow.DisplayGridlines = False

    Dim arr As Variant
    arr = rng.Value  ' 2次元配列（1-based）

    ' 先頭行の「最右列」が数値でない→ヘッダーありと推定
    Dim hasHeader As Boolean
    hasHeader = Not IsNumeric(arr(1, nCols))

    Dim dataStartRow As Long
    dataStartRow = IIf(hasHeader, 2, 1)

    Dim outCol As Long
    outCol = 2  ' B列開始（B:C → 1列空け → E:F → …）

    Dim c As Long, r As Long
    For c = 1 To nCols - 1
        Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
        dict.CompareMode = vbTextCompare  ' 大文字小文字を無視

        For r = dataStartRow To nRows
            Dim key As String
            key = Trim$(CStr(arr(r, c)))
            If Len(key) > 0 Then
                Dim amount As Double
                If IsNumeric(arr(r, nCols)) Then
                    amount = CDbl(arr(r, nCols))
                Else
                    amount = 0
                End If

                If dict.Exists(key) Then
                    dict(key) = dict(key) + amount
                Else
                    dict.Add key, amount
                End If
            End If
        Next r

        ' 見出し（1行目）※出力はデータを2行目から貼り付け
        Dim headerText As String
        If hasHeader Then
            headerText = CStr(arr(1, c))
            If Len(headerText) = 0 Then headerText = ColumnLetter(rng.Columns(c).Column) & "列"
        Else
            headerText = ColumnLetter(rng.Columns(c).Column) & "列"
        End If
        wsOut.Cells(1, outCol).Value = headerText
        wsOut.Cells(1, outCol + 1).Value = "合計"

        ' 明細（2行目以降に貼り付け）
        Dim pasteRows As Long: pasteRows = dict.Count
        If pasteRows > 0 Then
            Dim keys As Variant, vals As Variant
            keys = dict.keys
            vals = dict.Items

            Dim i As Long
            For i = 0 To pasteRows - 1
                wsOut.Cells(2 + i, outCol).Value = keys(i)
                wsOut.Cells(2 + i, outCol + 1).Value = vals(i)
            Next i

            ' --- 並べ替え（先頭行除外、左列で昇順）---
            Dim sortRange As Range
            Set sortRange = wsOut.Range(wsOut.Cells(2, outCol), wsOut.Cells(1 + pasteRows, outCol + 1))
            sortRange.Sort Key1:=wsOut.Cells(2, outCol), Order1:=xlAscending, Header:=xlNo
        End If

        ' --- 見た目調整（超うすい罫線／先頭行うすい色）---
        Call StyleBlock(wsOut, outCol, pasteRows)

        outCol = outCol + 3 ' 2列使って1列空け
    Next c

    wsOut.Columns.AutoFit
    Application.ScreenUpdating = True

    MsgBox "完了しました！シート「各種合計」をご確認ください。", vbInformation
End Sub

' 出力ブロックの装飾
Private Sub StyleBlock(ByVal ws As Worksheet, ByVal startCol As Long, ByVal dataRows As Long)
    Const HEADER_COLOR As Long = &HF2F2F2  ' RGB(242,242,242)
    Const BORDER_COLOR As Long = &HDDDDDD  ' RGB(221,221,221)

    ' ヘッダーの淡色
    With ws.Range(ws.Cells(1, startCol), ws.Cells(1, startCol + 1))
        .Interior.Color = HEADER_COLOR
    End With

    ' ブロック全体に薄い罫線（ヘッダー含む）
    Dim lastRow As Long
    lastRow = IIf(dataRows > 0, 1 + dataRows, 1)  ' ヘッダーのみでも枠を描く
    With ws.Range(ws.Cells(1, startCol), ws.Cells(lastRow, startCol + 1))
        With .Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = BORDER_COLOR
        End With
    End With
End Sub

' 列番号→列記号（1→A、27→AA）
Private Function ColumnLetter(ByVal colNum As Long) As String
    ColumnLetter = Split(Cells(1, colNum).Address(False, False), "$")(0)
End Function`;
}

/**
 * 各列合計マクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getColumnsSumMacroDescription() {
    return "指定した範囲の各列でデータを集計し、項目別の合計を作成します。";
}