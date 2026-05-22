Attribute VB_Name = "CopyToOpenBook"
Option Explicit

Public Sub CopyRangeToOpenBook()

    ' マクロ起動時点のアクティブシートを貼り付け先として確保
    Dim destSheet As Worksheet
    Set destSheet = ThisWorkbook.ActiveSheet

    ' STEP 1: コピー元ファイル選択
    Dim srcPath As Variant
    srcPath = Application.GetOpenFilename( _
        FileFilter:="Excelファイル (*.xlsx;*.xlsm;*.xls), *.xlsx;*.xlsm;*.xls", _
        Title:="コピー元ファイルを選択してください")
    If srcPath = False Then Exit Sub

    Dim srcWB As Workbook
    Set srcWB = Workbooks.Open(CStr(srcPath))

    ' STEP 2: コピー元範囲をマウスで選択
    Dim srcRange As Range
    On Error GoTo CancelDrag
    Set srcRange = Application.InputBox( _
        Prompt:="コピー元の範囲をドラッグで選択してください", _
        Title:="コピー元範囲の選択", _
        Type:=8)
    On Error GoTo 0

    ' STEP 3: コピー＆貼り付け（貼り付け先はA1固定）
    srcRange.Copy
    destSheet.Range("A1").PasteSpecial Paste:=xlPasteValues
    destSheet.Range("A1").PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    srcWB.Close False

    MsgBox "コピーが完了しました。", vbInformation
    Exit Sub

CancelDrag:
    On Error GoTo 0
    srcWB.Close False
End Sub
