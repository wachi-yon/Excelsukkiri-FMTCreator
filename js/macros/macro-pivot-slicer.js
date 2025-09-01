// ピボット+スライサーマクロ専用ファイル

/**
 * ピボット+スライサーマクロVBAコード生成関数
 * @returns {string} ピボット+スライサーマクロVBAコード
 */
function generatePivotSlicerMacroVBA() {
    return `
' ==========================================
' ピボット+スライサーマクロ
' ==========================================

Public Sub ピボットスライサー作成()
    Dim rng As Range
    On Error Resume Next
    Set rng = Application.InputBox( _
        Prompt:="ピボット元のセル範囲を選択してください（例：A1:H10000）。" & vbCrLf & _
                "※ 最右列が数値（合計）になります。", _
        Type:=8)
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub
    If rng.Areas.Count > 1 Then
        MsgBox "離れた複数範囲は不可です。1つの矩形範囲を選択してください。", vbExclamation
        Exit Sub
    End If

    Dim nRows As Long, nCols As Long
    nRows = rng.Rows.Count
    nCols = rng.Columns.Count
    If nCols < 2 Or nRows < 1 Then
        MsgBox "少なくとも2列以上の範囲を選択してください（最右列＝数値列）。", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' ==== 出力シート新規作成＆A列の幅を記憶 ====
    Dim wsOut As Worksheet
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("ピボットサマリ").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsOut.Name = "ピボットサマリ"
    wsOut.Activate
    ActiveWindow.DisplayGridlines = False

    Dim baseW As Double
    baseW = wsOut.Columns(1).ColumnWidth   ' ← 新規シート直後のA列幅

    ' ==== ヘッダー判定（先頭行の最右セルが数値ならヘッダー無しと推定） ====
    Dim hasHeader As Boolean
    hasHeader = Not IsNumeric(rng.Cells(1, nCols).Value)

    ' ==== ピボット用ソース準備（ヘッダー無しは一時シートで付与） ====
    Dim wsSrc As Worksheet, srcRng As Range
    Dim headers() As String, j As Long
    ReDim headers(1 To nCols)

    If hasHeader Then
        For j = 1 To nCols
            headers(j) = CStr(rng.Cells(1, j).Value)
            If Len(headers(j)) = 0 Then headers(j) = ColumnLetter(rng.Columns(j).Column) & "列"
        Next
        Set wsSrc = rng.Worksheet
        Set srcRng = rng
    Else
        Set wsSrc = CreateUniqueSheet("__PivotSrcTmp")
        For j = 1 To nCols
            headers(j) = ColumnLetter(rng.Columns(j).Column) & "列"
            wsSrc.Cells(1, j).Value = headers(j)
        Next
        Dim arr As Variant: arr = rng.Value
        wsSrc.Range(wsSrc.Cells(2, 1), wsSrc.Cells(nRows + 1, nCols)).Value = arr
        Set srcRng = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(nRows + 1, nCols))
        wsSrc.Visible = xlSheetVeryHidden
    End If

    ' ==== ピボット作成（B10） ====
    Dim pc As PivotCache, pt As PivotTable
    Set pc = ThisWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=srcRng)
    Set pt = pc.CreatePivotTable(TableDestination:=wsOut.Range("B10"), TableName:="PT_サマリ")

    ' 行フィールド：最右列以外（左→右）
    Dim pf As PivotField
    For j = 1 To nCols - 1
        Set pf = pt.PivotFields(headers(j))
        With pf
            .Orientation = xlRowField
            .Position = j
            .Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
            On Error Resume Next
            .ShowAllItems = False           ' 非OLAP：データのない項目を表示しない
            .ShowItemsWithNoData = False    ' OLAP向け（無い環境は無視）
            On Error GoTo 0
        End With
    Next

    ' 値：最右列の合計
    Dim dataField As PivotField
    Set dataField = pt.AddDataField(pt.PivotFields(headers(nCols)), "合計(" & headers(nCols) & ")", xlSum)
    dataField.NumberFormat = "#,##0"

    ' 表形式＆ラベル繰り返し／更新時に手動幅保持
    pt.RowAxisLayout xlTabularRow
    pt.RepeatAllLabels xlRepeatLabels
    pt.PreserveFormatting = True

    ' ピボットの ±（展開/折りたたみ）ボタンを非表示
    On Error Resume Next
    pt.ShowDrillIndicators = False
    pt.ShowItemsWithNoDataOnRows = False
    pt.ShowItemsWithNoDataOnColumns = False
    On Error GoTo 0

    ' (blank)/(空白) を隠す
    HideBlankItemsInRows pt

    ' ==== スライサー作成（C1～9行） ====
    Dim slicerCount As Long: slicerCount = nCols - 1           ' 最右の1つ手前まで
    Dim idx As Long
    Dim sc As SlicerCache, sl As Slicer
    Dim slicers() As Slicer
    If slicerCount > 0 Then ReDim slicers(1 To slicerCount)

    For idx = 1 To slicerCount
        On Error Resume Next
        Set sc = ActiveWorkbook.SlicerCaches.Add2(pt, pt.PivotFields(headers(idx)))
        If sc Is Nothing Then Set sc = ActiveWorkbook.SlicerCaches.Add(pt, pt.PivotFields(headers(idx)))
        On Error GoTo 0

        If Not sc Is Nothing Then
            ' 録画マクロ相当の設定（“データのないアイテムを非表示にする” 等）
            On Error Resume Next
            sc.CrossFilterType = xlSlicerCrossFilterHideButtonsWithNoData ' データのないアイテムを非表示
            sc.SortItems = xlSlicerSortAscending                           ' 昇順
            sc.SortUsingCustomLists = True                                  ' カスタムリスト使用
            sc.ShowAllItems = True                                          ' 全アイテム保持（無データは非表示）
            sc.SlicerCacheLevels(1).ShowItemsWithNoData = False             ' 念のためレベルにも適用
            On Error GoTo 0

            Set sl = sc.slicers.Add(wsOut)
            With sl
                .Caption = headers(idx)        ' 例：「商品名」
                .DisplayHeader = True
                .Name = "sl_" & idx & "_" & headers(idx)
                .Shape.Placement = xlFreeFloating
                .Shape.Locked = True
            End With

            Set slicers(idx) = sl
        End If
    Next idx

    ' ==== 列幅を“新規作成直後のA列幅”で統一 ====
    Dim lastSlicerCol As Long
    If slicerCount > 0 Then
        lastSlicerCol = 2 + (slicerCount * 2)   ' C:D → … の右端列番号
    Else
        lastSlicerCol = 2
    End If

    Dim lastPivotCol As Long
    lastPivotCol = pt.TableRange2.Columns(pt.TableRange2.Columns.Count).Column

    Dim lastCol As Long
    lastCol = IIf(lastSlicerCol > lastPivotCol, lastSlicerCol, lastPivotCol)

    wsOut.Range(wsOut.Columns(1), wsOut.Columns(lastCol)).ColumnWidth = baseW

    ' ==== 幅統一後、スライサーを C:D / E:F … × 1～9行へきっちり再配置 ====
    Dim startCol As Long
    Dim box As Range
    For idx = 1 To slicerCount
        If Not slicers(idx) Is Nothing Then
            startCol = 3 + (idx - 1) * 2   ' C=3
            Set box = wsOut.Range(wsOut.Cells(1, startCol), wsOut.Cells(9, startCol + 1))
            With slicers(idx).Shape
                .Left = box.Left
                .Top = box.Top
                .Width = box.Width
                .Height = box.Height
            End With
        End If
    Next idx

    Application.ScreenUpdating = True
    MsgBox "完了！", vbInformation
End Sub

' --- (blank)/(空白) を行フィールドから非表示 ---
Private Sub HideBlankItemsInRows(ByVal pt As PivotTable)
    Dim pf As PivotField, pi As PivotItem
    For Each pf In pt.RowFields
        On Error Resume Next
        pf.PivotItems("(blank)").Visible = False
        pf.PivotItems("(空白)").Visible = False
        On Error GoTo 0
        For Each pi In pf.PivotItems
            Dim cap As String
            cap = Trim$(Replace$(Replace$(pi.Caption, " ", ""), "　", "")) ' 半角/全角空白除去
            If LCase$(cap) = "(blank)" Or cap = "(空白)" Then
                On Error Resume Next
                pi.Visible = False
                On Error GoTo 0
            End If
        Next pi
    Next pf
End Sub

' ===== ヘルパー =====
Private Function ColumnLetter(ByVal colNum As Long) As String
    ColumnLetter = Split(Cells(1, colNum).Address(False, False), "$")(0)
End Function

Private Function CreateUniqueSheet(ByVal baseName As String) As Worksheet
    Dim nameTry As String, i As Long
    nameTry = baseName: i = 1
    Do While SheetExists(nameTry)
        i = i + 1
        nameTry = baseName & CStr(i)
    Loop
    Set CreateUniqueSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    CreateUniqueSheet.Name = nameTry
End Function

Private Function SheetExists(ByVal nameTry As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, nameTry, vbTextCompare) = 0 Then
            SheetExists = True: Exit Function
        End If
    Next ws
    SheetExists = False
End Function
`;
}

/**
 * ピボット+スライサーマクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getPivotSlicerMacroDescription() {
    return "ピボットテーブル作成とスライサー設定を行います。";
}