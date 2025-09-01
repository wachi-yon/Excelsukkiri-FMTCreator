// 各列マスタマクロ専用ファイル

/**
 * 各列マスタマクロVBAコード生成関数
 * @returns {string} 各列マスタマクロVBAコード
 */
function generateColumnsMasterMacroVBA() {
    return `
' ==========================================
' 各列マスタマクロ
' ==========================================
Public Sub 各列マスタ()
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.InputBox( _
        Prompt:="セル範囲を選択してください！（例：A1:H1000）" & vbCrLf & "※ 最右列は数値列想定（ヘッダー判定用）", Type:=8)
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub
    If rng.Areas.Count > 1 Then
        MsgBox "複数の離れた範囲は不可です。1つの矩形範囲を選択してください。", vbExclamation
        Exit Sub
    End If

    Dim nRows As Long, nCols As Long
    nRows = rng.Rows.Count
    nCols = rng.Columns.Count
    If nCols < 1 Or nRows < 1 Then
        MsgBox "範囲が不正です。", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' 既存の「各列マスタ」を削除して新規作成
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("各列マスタ").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Dim wsOut As Worksheet
    Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsOut.Name = "各列マスタ"
    wsOut.Activate
    ActiveWindow.DisplayGridlines = False

    Dim arr As Variant
    arr = rng.Value  ' 1-based 2次元

    ' 先頭行の最右列が数値でなければヘッダーありと推定
    Dim hasHeader As Boolean
    hasHeader = Not IsNumeric(arr(1, nCols))

    Dim dataStartRow As Long
    dataStartRow = IIf(hasHeader, 2, 1)

    Dim outCol As Long: outCol = 2  ' B列開始（[ユニーク, _マスタ] の2列＋1列空け → 3列刻み）

    Dim c As Long, r As Long
    For c = 1 To IIf(nCols >= 2, nCols - 1, nCols) ' 最右列は数値列想定なので除外
        Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
        dict.CompareMode = vbTextCompare

        ' ユニーク抽出（空白は除外）
        For r = dataStartRow To nRows
            Dim key As String
            key = Trim$(CStr(arr(r, c)))
            If Len(key) > 0 Then
                If Not dict.Exists(key) Then dict.Add key, True
            End If
        Next r

        ' ヘッダー名
        Dim baseHeader As String
        If hasHeader Then
            baseHeader = CStr(arr(1, c))
            If Len(baseHeader) = 0 Then baseHeader = ColumnLetter(rng.Columns(c).Column) & "列"
        Else
            baseHeader = ColumnLetter(rng.Columns(c).Column) & "列"
        End If
        wsOut.Cells(1, outCol).Value = baseHeader
        wsOut.Cells(1, outCol + 1).Value = baseHeader & "_マスタ"

        ' データ貼り付け（2行目から）
        Dim pasteRows As Long: pasteRows = dict.Count
        If pasteRows > 0 Then
            Dim keys As Variant, i As Long
            keys = dict.keys
            For i = 0 To pasteRows - 1
                wsOut.Cells(2 + i, outCol).Value = keys(i)
                ' 右列（_マスタ）は空欄のまま（手入力用）
            Next i

            ' 先頭行除外で左列（ユニーク）を昇順ソート
            Dim sortRange As Range
            Set sortRange = wsOut.Range(wsOut.Cells(2, outCol), wsOut.Cells(1 + pasteRows, outCol + 1))
            sortRange.Sort Key1:=wsOut.Cells(2, outCol), Order1:=xlAscending, Header:=xlNo
        End If

        ' 列幅：元データの列幅を2列ともに適用（_マスタ列も同じ幅）
        Dim srcW As Double
        srcW = rng.Columns(c).ColumnWidth
        wsOut.Columns(outCol).ColumnWidth = srcW
        wsOut.Columns(outCol + 1).ColumnWidth = srcW

        ' 見た目（薄い罫線／ヘッダー淡色）
        StyleBlockMaster wsOut, outCol, pasteRows

        outCol = outCol + 3 ' 2列使って1列空け
    Next c

    Application.ScreenUpdating = True
    MsgBox "完了！シート「各列マスタ」を作成しました。", vbInformation
End Sub

' 見た目：薄い罫線＆ヘッダー淡色
Private Sub StyleBlockMaster(ByVal ws As Worksheet, ByVal startCol As Long, ByVal dataRows As Long)
    Const HEADER_COLOR As Long = &HF2F2F2  ' RGB(242,242,242)
    Const BORDER_COLOR As Long = &HDDDDDD  ' RGB(221,221,221)

    ' ヘッダー装飾
    With ws.Range(ws.Cells(1, startCol), ws.Cells(1, startCol + 1))
        .Interior.Color = HEADER_COLOR
        .Font.Bold = True
    End With

    ' 枠線（ヘッダー含む）
    Dim lastRow As Long: lastRow = IIf(dataRows > 0, 1 + dataRows, 1)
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
End Function


`;
}

/**
 * 各列マスタマクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getColumnsMasterMacroDescription() {
    return "指定した範囲の各列でデータを集計し、マスタデータを作成します。";
}