// バックアップマクロ専用ファイル

/**
 * バックアップマクロVBAコード生成関数
 * @returns {string} バックアップマクロVBAコード
 */
function generateBackupMacroVBA() {
    return `
' ==========================================
' バックアップマクロ
' ==========================================

Public Sub バックアップ作成()
    On Error GoTo BackupErrorHandler
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    Dim backupFolder As String
    Dim backupFileName As String
    Dim timeStamp As String
    
    ' Create timestamp
    timeStamp = Format(Now, "yyyymmdd")
    backupFolder = ThisWorkbook.Path & "\\backup\\"
    
    ' Create backup folder if it doesn't exist
    If Dir(backupFolder, vbDirectory) = "" Then
        MkDir backupFolder
    End If
    
    ' Create backup filename using workbook name and date
    Dim workbookName As String
    workbookName = Left(ThisWorkbook.Name, Len(ThisWorkbook.Name) - 5) ' Remove .xlsm extension
    backupFileName = backupFolder & workbookName & "_" & timeStamp & ".xlsm"
    
    ' Save backup
    ThisWorkbook.SaveCopyAs backupFileName
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "バックアップが完了しました！" & vbNewLine & backupFileName, vbInformation, "バックアップ完了"
    Exit Sub
    
BackupErrorHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "バックアップ中にエラーが発生しました: " & Err.Description, vbCritical, "バックアップエラー"
End Sub`;
}

/**
 * バックアップマクロの説明テキスト
 * @returns {string} 説明テキスト
 */
function getBackupMacroDescription() {
    return "ファイルの自動バックアップを作成します。日時付きのファイル名で保存されます。";
}