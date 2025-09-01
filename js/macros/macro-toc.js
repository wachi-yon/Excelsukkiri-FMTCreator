// 目次作成マクロ専用ファイル

/**
 * 目次作成マクロVBAコード生成関数
 * @returns {string} 目次作成マクロVBAコード
 */
function generateTocMacroVBA() {
    return `
' ==========================================
' 目次作成マクロ
' ==========================================

Public Sub 目次シート作成()
    Const TOC_NAME As String = "目次"
    Dim ws As Worksheet, toc As Worksheet
    Dim exists As Boolean
    Dim resp As VbMsgBoxResult
    Dim startRow As Long, r As Long, lastRow As Long
    Dim prevScrn As Boolean, prevAlerts As Boolean
    Dim rng As Range

    prevScrn = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    '--- 既存チェック
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = TOC_NAME Then
            exists = True
            Exit For
        End If
    Next ws

    If exists Then
        resp = MsgBox("シート「" & TOC_NAME & "」は既にあります。新しく作り変えますか？", _
                      vbYesNo + vbQuestion, "目次の作成")
        If resp = vbNo Then GoTo TidyUp Else ws.Delete
    End If

    '--- 目次シート作成（先頭に追加）
    Set toc = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
    On Error Resume Next
    toc.Name = TOC_NAME
    If Err.Number <> 0 Then
        MsgBox "シート名の変更に失敗しました。", vbExclamation
        Err.Clear
    End If
    On Error GoTo 0

    With toc
        ' タイトル
        With .Range("B1")
            .Value = "目次"
            .Font.Bold = True
            .Font.Size = 20
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .RowHeight = 36
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Weight = xlMedium
        End With

        ' ヘッダー
        startRow = 3
        .Range("A" & startRow).Value = "シート名"
        .Range("B" & startRow).Value = "説明"
        .Range("C" & startRow).Value = "備考"
        With .Range("A" & startRow & ":C" & startRow)
            .Font.Bold = True
            .Interior.Color = RGB(242, 242, 242) '薄いグレー
            .HorizontalAlignment = xlCenter
        End With

        ' データ行の書き込み（ハイパーリンク、プレースホルダ）
        r = startRow + 1
        For Each ws In ThisWorkbook.Worksheets
            If ws.Visible = xlSheetVisible And ws.Name <> TOC_NAME Then
                .Hyperlinks.Add Anchor:=.Cells(r, "A"), Address:="", _
                    SubAddress:="'" & ws.Name & "'!A1", TextToDisplay:=ws.Name
                .Cells(r, "B").Value = "説明をここに入力"
                .Cells(r, "C").Value = "備考-"
                r = r + 1
            End If
        Next ws

        lastRow = r - 1
        If lastRow < startRow Then lastRow = startRow ' データが無くても枠は整える

        Set rng = .Range("A" & startRow & ":C" & lastRow)

        '--- 罫線（テーブル化なし）
        With rng.Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
        ' 外枠だけ少し強調
        rng.BorderAround LineStyle:=xlContinuous, Weight:=xlMedium

        ' 体裁
        .Columns("A").ColumnWidth = 28
        .Columns("B").ColumnWidth = 40
        .Columns("C").ColumnWidth = 24
        .Range("B" & (startRow + 1) & ":C" & lastRow).HorizontalAlignment = xlLeft
        .Rows(startRow + 1 & ":" & lastRow).RowHeight = 18

        ' グリッド線（ウィンドウ表示の枠線）を非表示
        .Activate
        ActiveWindow.DisplayGridlines = False
    End With

TidyUp:
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScrn
End Sub
`;
}

/**
 * 目次作成マクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getTocMacroDescription() {
    return "全シートの一覧と説明を含む目次シートを自動作成します。";
}