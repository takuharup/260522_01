Attribute VB_Name = "CopyToOpenBook"
Option Explicit

Public Sub CopyRangeToOpenBook()

    ' STEP 1: コピー元ファイル選択
    Dim srcPath As Variant
    srcPath = Application.GetOpenFilename( _
        FileFilter:="Excelファイル (*.xlsx;*.xlsm;*.xls), *.xlsx;*.xlsm;*.xls", _
        Title:="コピー元ファイルを選択してください")
    If srcPath = False Then Exit Sub

    ' STEP 2: コピー元シートの選択
    Dim srcWB As Workbook
    Set srcWB = Workbooks.Open(CStr(srcPath))

    Dim sheetList As String
    Dim ws As Worksheet
    For Each ws In srcWB.Worksheets
        sheetList = sheetList & ws.Name & vbCrLf
    Next ws

    Dim sheetName As String
    sheetName = InputBox( _
        "シート名を入力してください:" & vbCrLf & vbCrLf & sheetList, _
        "シートの選択")
    If sheetName = "" Then
        srcWB.Close False
        Exit Sub
    End If

    Dim srcWS As Worksheet
    On Error Resume Next
    Set srcWS = srcWB.Worksheets(sheetName)
    On Error GoTo 0
    If srcWS Is Nothing Then
        MsgBox "シート「" & sheetName & "」が見つかりません。", vbExclamation
        srcWB.Close False
        Exit Sub
    End If

    ' STEP 3: コピー元範囲の入力
    Dim rangeAddr As String
    rangeAddr = InputBox( _
        "コピー元の範囲を入力してください（例: A1:D30）", _
        "範囲の指定")
    If rangeAddr = "" Then
        srcWB.Close False
        Exit Sub
    End If

    Dim srcRange As Range
    On Error Resume Next
    Set srcRange = srcWS.Range(rangeAddr)
    On Error GoTo 0
    If srcRange Is Nothing Then
        MsgBox "無効な範囲アドレスです: " & rangeAddr, vbExclamation
        srcWB.Close False
        Exit Sub
    End If

    ' STEP 4: 貼り付け先ブックの選択
    Dim destCandidates() As Workbook
    Dim destCount As Integer
    destCount = 0

    Dim wb As Workbook
    For Each wb In Workbooks
        If wb.Name <> ThisWorkbook.Name And wb.Name <> srcWB.Name Then
            ReDim Preserve destCandidates(destCount)
            Set destCandidates(destCount) = wb
            destCount = destCount + 1
        End If
    Next wb

    Dim destWB As Workbook
    Select Case destCount
        Case 0
            MsgBox "貼り付け先のExcelを開いてから実行してください。", vbExclamation
            srcWB.Close False
            Exit Sub
        Case 1
            Set destWB = destCandidates(0)
        Case Else
            Dim bookList As String
            Dim k As Integer
            For k = 0 To destCount - 1
                bookList = bookList & k + 1 & ": " & destCandidates(k).Name & vbCrLf
            Next k
            Dim choice As String
            choice = InputBox( _
                "貼り付け先を番号で選択してください:" & vbCrLf & vbCrLf & bookList, _
                "貼り付け先の選択")
            If choice = "" Then
                srcWB.Close False
                Exit Sub
            End If
            If Not IsNumeric(choice) Then
                MsgBox "番号を入力してください。", vbExclamation
                srcWB.Close False
                Exit Sub
            End If
            Dim idx As Integer
            idx = CInt(choice) - 1
            If idx < 0 Or idx >= destCount Then
                MsgBox "無効な番号です。", vbExclamation
                srcWB.Close False
                Exit Sub
            End If
            Set destWB = destCandidates(idx)
    End Select

    ' STEP 5: 貼り付け先範囲のドラッグ選択
    destWB.Activate

    Dim destRange As Range
    On Error GoTo CancelDrag
    Set destRange = Application.InputBox( _
        Prompt:="貼り付け先をドラッグで選択してください", _
        Title:="貼り付け先の選択", _
        Type:=8)
    On Error GoTo 0

    ' STEP 6: コピー＆貼り付け
    srcRange.Copy
    destRange.PasteSpecial Paste:=xlPasteValues
    destRange.PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    srcWB.Close False

    ' STEP 7: 完了通知
    MsgBox "コピーが完了しました。", vbInformation
    Exit Sub

CancelDrag:
    On Error GoTo 0
    srcWB.Close False
End Sub
