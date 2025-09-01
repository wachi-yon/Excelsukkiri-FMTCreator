// 選択シートだけPDF化マクロ専用ファイル

/**
 * 選択シートだけPDF化マクロVBAコード生成関数
 * @returns {string} 選択シートだけPDF化マクロVBAコード
 */
function generatePdfSelectedMacroVBA() {
    return `
' ==========================================
' 選択シートだけPDF化するマクロ
' ==========================================

Public Sub PDF化_選択シートのみ()
    On Error GoTo ErrHandler
    
    Dim wb As Workbook
    Set wb = ThisWorkbook
    
    ' ブックが未保存だとパスが取れない
    If Len(wb.Path) = 0 Then
        MsgBox "このブックを一度保存してから実行してください。", vbExclamation
        Exit Sub
    End If
    
    ' 一つ上の階層のパスを取得
    Dim currPath As String, parentPath As String
    Dim sep As String, p As Long
    sep = Application.PathSeparator
    currPath = wb.Path
    p = InStrRev(currPath, sep)
    If p = 0 Then
        MsgBox "親フォルダを特定できませんでした。", vbCritical
        Exit Sub
    End If
    parentPath = Left$(currPath, p - 1)
    
    ' PDFフォルダを作成（なければ）
    Dim pdfFolder As String
    pdfFolder = parentPath & sep & "PDF"
    If Dir(pdfFolder, vbDirectory) = vbNullString Then
        MkDir pdfFolder
    End If
    
    ' ファイル名：ブック名（拡張子抜き）_yyyymmdd.pdf
    Dim baseName As String, dotPos As Long
    dotPos = InStrRev(wb.Name, ".")
    If dotPos > 0 Then
        baseName = Left$(wb.Name, dotPos - 1)
    Else
        baseName = wb.Name
    End If
    
    Dim fileName As String, fullPath As String
    fileName = baseName & "_" & Format(Date, "yyyymmdd") & ".pdf"
    fullPath = pdfFolder & sep & fileName
    
    ' 同名が存在したらタイムスタンプで被り回避
    If Dir(fullPath) <> vbNullString Then
        fullPath = pdfFolder & sep & baseName & "_" & Format(Now, "yyyymmdd_HHMMSS") & ".pdf"
    End If
    
    ' 選択シートをPDF化（複数選択にも対応）
    Dim selCount As Long
    selCount = ActiveWindow.SelectedSheets.Count
    
    If selCount <= 1 Then
        ' 単一シート
        ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, _
            Filename:=fullPath, Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, IgnorePrintAreas:=False, _
            OpenAfterPublish:=False
    Else
        ' 複数シート：一時ブックにコピーしてからPDF出力
        Dim tempWb As Workbook
        ActiveWindow.SelectedSheets.Copy
        Set tempWb = ActiveWorkbook
        
        tempWb.ExportAsFixedFormat Type:=xlTypePDF, _
            Filename:=fullPath, Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, IgnorePrintAreas:=False, _
            OpenAfterPublish:=False
        
        tempWb.Close SaveChanges:=False
    End If
    
    MsgBox "PDFを保存しました：" & vbCrLf & fullPath, vbInformation
    Exit Sub

ErrHandler:
    MsgBox "保存中にエラーが発生しました。" & vbCrLf & Err.Number & " - " & Err.Description, vbCritical
End Sub

`;
}

/**
 * 選択シートだけPDF化マクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getPdfSelectedMacroDescription() {
    return "選択されたシートのみをPDF化します（まとめて1ファイル/個別ファイル）。";
}