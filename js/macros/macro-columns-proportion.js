// 各列構成比マクロ専用ファイル

/**
 * 各列構成比マクロVBAコード生成関数
 * @returns {string} 各列構成比マクロVBAコード
 */
function generateColumnsProportionMacroVBA() {
    return `
' ==========================================
' 各列構成比マクロ
' ==========================================

Public Sub 各列構成比()  ' 構成比対応版
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.InputBox( _
        Prompt:="セル範囲を選択してください！（例：A1:H1000）" & vbCrLf & _
                "※ 最右列が合計の対象数値列になります", _
        Type:=8)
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

    ' 既存の「各列構成比」を削除して新規作成
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("各列構成比").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Dim wsOut As Worksheet
    Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsOut.Name = "各列構成比"

    ' このシートのグリッド線をOFF
    wsOut.Activate
    ActiveWindow.DisplayGridlines = False

    Dim arr As Variant
    arr = rng.Value  ' 1-based 2次元

    ' 先頭行の最右列が数値でなければヘッダーありと推定
    Dim hasHeader As Boolean
    hasHeader = Not IsNumeric(arr(1, nCols))

    Dim dataStartRow As Long
    dataStartRow = IIf(hasHeader, 2, 1)

    Dim outCol As Long: outCol = 2  ' B列開始（[キー,合計,構成比] の3列 + 1列空け → 4列刻み）

    Dim c As Long, r As Long
    For c = 1 To nCols - 1
        Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
        dict.CompareMode = vbTextCompare

        ' 集計：キーごとに合計
        For r = dataStartRow To nRows
            Dim key As String
            key = Trim$(CStr(arr(r, c)))
            If Len(key) > 0 Then
                If IsNumeric(arr(r, nCols)) Then
                    Dim amount As Double
                    amount = CDbl(arr(r, nCols))
                    If dict.Exists(key) Then
                        dict(key) = dict(key) + amount
                    Else
                        dict.Add key, amount
                    End If
                End If
            End If
        Next r

        ' 見出し（1行目）／データは2行目から
        Dim headerText As String
        If hasHeader Then
            headerText = CStr(arr(1, c))
            If Len(headerText) = 0 Then headerText = ColumnLetter(rng.Columns(c).Column) & "列"
        Else
            headerText = ColumnLetter(rng.Columns(c).Column) & "列"
        End If
        wsOut.Cells(1, outCol).Value = headerText
        wsOut.Cells(1, outCol + 1).Value = "合計"
        wsOut.Cells(1, outCol + 2).Value = "構成比"

        Dim pasteRows As Long: pasteRows = dict.Count
        Dim totalSum As Double: totalSum = 0

        If pasteRows > 0 Then
            Dim keys As Variant, vals As Variant, i As Long
            keys = dict.keys: vals = dict.Items

            ' まず [キー, 合計] を貼り付けつつ totalSum を計算
            For i = 0 To pasteRows - 1
                wsOut.Cells(2 + i, outCol).Value = keys(i)
                wsOut.Cells(2 + i, outCol + 1).Value = vals(i)
                totalSum = totalSum + vals(i)
            Next

            ' 先頭行除外でキー列昇順に並べ替え（構成比列はまだ空でもOK）
            Dim sortRange As Range
            Set sortRange = wsOut.Range(wsOut.Cells(2, outCol), wsOut.Cells(1 + pasteRows, outCol + 2))
            sortRange.Sort Key1:=wsOut.Cells(2, outCol), Order1:=xlAscending, Header:=xlNo

            ' 構成比を計算して右列に格納（%形式）
            If totalSum <> 0 Then
                For i = 0 To pasteRows - 1
                    Dim v As Double
                    v = wsOut.Cells(2 + i, outCol + 1).Value
                    wsOut.Cells(2 + i, outCol + 2).Value = v / totalSum
                Next
            Else
                For i = 0 To pasteRows - 1
                    wsOut.Cells(2 + i, outCol + 2).Value = 0
                Next
            End If

            ' 合計行を最下行に追加（合計, 100%）
            Dim totalRow As Long
            totalRow = 2 + pasteRows
            wsOut.Cells(totalRow, outCol).Value = "合計"
            wsOut.Cells(totalRow, outCol + 1).Value = totalSum
            wsOut.Cells(totalRow, outCol + 2).Value = 1  ' 100%

            ' 表示形式
            wsOut.Range(wsOut.Cells(2, outCol + 1), wsOut.Cells(totalRow, outCol + 1)).NumberFormatLocal = "#,##0"
            wsOut.Range(wsOut.Cells(2, outCol + 2), wsOut.Cells(totalRow, outCol + 2)).NumberFormatLocal = "0.0%"

            ' 見た目（薄い罫線／ヘッダー淡色／合計行太字）
            StyleBlock3 wsOut, outCol, pasteRows, True
        Else
            ' データが0件でも合計行は出す（0, 100%）
            Dim totalRow2 As Long: totalRow2 = 2
            wsOut.Cells(totalRow2, outCol).Value = "合計"
            wsOut.Cells(totalRow2, outCol + 1).Value = 0
            wsOut.Cells(totalRow2, outCol + 2).Value = 1
            wsOut.Range(wsOut.Cells(2, outCol + 1), wsOut.Cells(totalRow2, outCol + 1)).NumberFormatLocal = "#,##0"
            wsOut.Range(wsOut.Cells(2, outCol + 2), wsOut.Cells(totalRow2, outCol + 2)).NumberFormatLocal = "0.0%"
            StyleBlock3 wsOut, outCol, 0, True
        End If

        outCol = outCol + 4  ' 3列使って1列空け
    Next c

    wsOut.Columns.AutoFit
    Application.ScreenUpdating = True

    MsgBox "完了！シート「各列構成比」に合計・構成比付きで出力しました。", vbInformation
End Sub

' 出力ブロックの装飾（薄い罫線／先頭行淡色／合計行太字）
Private Sub StyleBlock3(ByVal ws As Worksheet, ByVal startCol As Long, ByVal dataRows As Long, ByVal hasTotal As Boolean)
    Const HEADER_COLOR As Long = &HF2F2F2  ' RGB(242,242,242)
    Const BORDER_COLOR As Long = &HDDDDDD  ' RGB(221,221,221)

    ' ヘッダー
    With ws.Range(ws.Cells(1, startCol), ws.Cells(1, startCol + 2))
        .Interior.Color = HEADER_COLOR
        .Font.Bold = True
    End With

    ' 罫線（ヘッダー～最終行）
    Dim lastRow As Long
    lastRow = 1 + dataRows + IIf(hasTotal, 1, 0)
    With ws.Range(ws.Cells(1, startCol), ws.Cells(lastRow, startCol + 2))
        With .Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = BORDER_COLOR
        End With
    End With

    ' 合計行を太字
    If hasTotal Then
        ws.Range(ws.Cells(1 + dataRows + 1, startCol), ws.Cells(1 + dataRows + 1, startCol + 2)).Font.Bold = True
    End If
End Sub

' 列番号→列記号（1→A、27→AA）
Private Function ColumnLetter(ByVal colNum As Long) As String
    ColumnLetter = Split(Cells(1, colNum).Address(False, False), "$")(0)
End Function


`;
}

/**
 * 各列構成比マクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getColumnsProportionMacroDescription() {
    return "指定した範囲の各列でデータを集計し、項目別の構成比（割合）を作成します。";
}