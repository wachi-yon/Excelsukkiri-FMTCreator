// 各列平均マクロ専用ファイル

/**
 * 各列平均マクロVBAコード生成関数
 * @returns {string} 各列平均マクロVBAコード
 */
function generateColumnsAverageMacroVBA() {
    return `
' ==========================================
' 各列平均マクロ
' ==========================================

Public Sub 各列平均()
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.InputBox(Prompt:="セル範囲を選択してください！（例：A1:H1000）" & vbCrLf & "※ 最右列が平均対象の数値列になります", Type:=8)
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
        MsgBox "少なくとも2列以上の範囲を選択してください。（最後の列は平均対象の数値列）", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' 既存の「各列平均」を削除して新規作成
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("各列平均").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Dim wsOut As Worksheet
    Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsOut.Name = "各列平均"

    ' グリッド線OFF（このシートの表示）
    wsOut.Activate
    ActiveWindow.DisplayGridlines = False

    Dim arr As Variant
    arr = rng.Value  ' 1-based 2次元配列

    ' 先頭行の「最右列」が数値でない→ヘッダーありと推定
    Dim hasHeader As Boolean
    hasHeader = Not IsNumeric(arr(1, nCols))

    Dim dataStartRow As Long
    dataStartRow = IIf(hasHeader, 2, 1)

    Dim outCol As Long
    outCol = 2  ' B列開始（B:C / E:F / …）

    Dim c As Long, r As Long
    For c = 1 To nCols - 1
        Dim sumDict As Object: Set sumDict = CreateObject("Scripting.Dictionary")
        Dim cntDict As Object: Set cntDict = CreateObject("Scripting.Dictionary")
        sumDict.CompareMode = vbTextCompare
        cntDict.CompareMode = vbTextCompare

        For r = dataStartRow To nRows
            Dim key As String
            key = Trim$(CStr(arr(r, c)))
            If Len(key) > 0 Then
                If IsNumeric(arr(r, nCols)) And Not IsEmpty(arr(r, nCols)) Then
                    Dim v As Double
                    v = CDbl(arr(r, nCols))
                    If sumDict.Exists(key) Then
                        sumDict(key) = sumDict(key) + v
                        cntDict(key) = cntDict(key) + 1
                    Else
                        sumDict.Add key, v
                        cntDict.Add key, 1
                    End If
                Else
                    ' 非数値の最右列は平均の対象外（母数に含めない）
                    If Not sumDict.Exists(key) Then
                        ' 何もしない（後で見出しだけになるのを避けたいならここで0初期化も可）
                    End If
                End If
            End If
        Next r

        ' 見出し（1行目）／データは2行目から貼り付け
        Dim headerText As String
        If hasHeader Then
            headerText = CStr(arr(1, c))
            If Len(headerText) = 0 Then headerText = GetColumnLetter(rng.Columns(c).Column) & "列"
        Else
            headerText = GetColumnLetter(rng.Columns(c).Column) & "列"
        End If
        wsOut.Cells(1, outCol).Value = headerText
        wsOut.Cells(1, outCol + 1).Value = "平均"

        ' データ貼り付け
        Dim pasteRows As Long
        pasteRows = sumDict.Count

        If pasteRows > 0 Then
            Dim keys As Variant, i As Long
            keys = sumDict.keys
            For i = 0 To pasteRows - 1
                Dim k As String
                k = keys(i)
                wsOut.Cells(2 + i, outCol).Value = k
                If cntDict.Exists(k) And cntDict(k) > 0 Then
                    wsOut.Cells(2 + i, outCol + 1).Value = sumDict(k) / cntDict(k)
                Else
                    wsOut.Cells(2 + i, outCol + 1).Value = 0
                End If
            Next i

            ' 先頭行を除外して左列で昇順ソート
            If pasteRows > 1 Then
                Dim sortRange As Range
                Set sortRange = wsOut.Range(wsOut.Cells(2, outCol), wsOut.Cells(1 + pasteRows, outCol + 1))
                sortRange.Sort Key1:=wsOut.Cells(2, outCol), Order1:=xlAscending, Header:=xlNo
            End If

            ' 数値列を見やすく（桁区切りや小数桁は好みに合わせて変更OK）
            wsOut.Range(wsOut.Cells(2, outCol + 1), wsOut.Cells(1 + pasteRows, outCol + 1)).NumberFormatLocal = "0"
        End If

        ' 見た目（薄い罫線／先頭行淡色）
        StyleBlockAvg wsOut, outCol, pasteRows

        outCol = outCol + 3  ' 2列使って1列空け
    Next c

    wsOut.Columns.AutoFit
    Application.ScreenUpdating = True

    MsgBox "完了！シート「各列平均」をご確認ください。", vbInformation
End Sub

' 出力ブロックの装飾（薄い罫線／先頭行淡色）
Private Sub StyleBlockAvg(ByVal ws As Worksheet, ByVal startCol As Long, ByVal dataRows As Long)
    Const HEADER_COLOR As Long = &HF2F2F2  ' RGB(242,242,242)
    Const BORDER_COLOR As Long = &HDDDDDD  ' RGB(221,221,221)

    ' ヘッダー淡色
    With ws.Range(ws.Cells(1, startCol), ws.Cells(1, startCol + 1))
        .Interior.Color = HEADER_COLOR
        .Font.Bold = True
    End With

    ' ブロック全体に超うすい罫線
    Dim lastRow As Long: lastRow = IIf(dataRows > 0, 1 + dataRows, 1)
    With ws.Range(ws.Cells(1, startCol), ws.Cells(lastRow, startCol + 1))
        With .Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = BORDER_COLOR
        End With
    End With
End Sub

' 列番号→列記号（1→A、27→AA）※既存の関数名と衝突しないよう別名
Private Function GetColumnLetter(ByVal colNum As Long) As String
    GetColumnLetter = Split(Cells(1, colNum).Address(False, False), "$")(0)
End Function

`;
}

/**
 * 各列平均マクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getColumnsAverageMacroDescription() {
    return "指定した範囲の各列でデータを集計し、項目別の平均を作成します。";
}