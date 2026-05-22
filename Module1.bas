Attribute VB_Name = "Module1"
Option Explicit

' 数値フォーマット: 末尾の不要なゼロと小数点を除去
Public Function FormatValue(v As Double) As String
    Dim s As String
    s = Format(v, "0.##########")
    FormatValue = s
End Function

' Sheet1のUsedRangeからSTRUDL荷重組合せテキストを生成
Public Function GenerateCombText() As String
    Dim ws As Worksheet
    Dim ur As Range
    Dim lastRow As Long, lastCol As Long
    Dim firstDataRow As Long, firstDataCol As Long
    Dim i As Long, j As Long
    Dim combNum As Long, loadNum As Long
    Dim cellVal As Variant
    Dim line As String
    Dim result As String
    Dim hasData As Boolean

    Set ws = ThisWorkbook.Sheets("Sheet1")
    Set ur = ws.UsedRange

    ' UsedRangeの先頭行・列インデックス
    firstDataRow = ur.Row
    firstDataCol = ur.Column
    lastRow = firstDataRow + ur.Rows.Count - 1
    lastCol = firstDataCol + ur.Columns.Count - 1

    ' データが最低2行2列必要（1行目:ヘッダー、A列:ヘッダー）
    If ur.Rows.Count < 2 Or ur.Columns.Count < 2 Then
        GenerateCombText = ""
        Exit Function
    End If

    result = ""

    ' j列 = コンバイン番号列（firstDataCol+1 から lastCol）
    For j = firstDataCol + 1 To lastCol
        ' 1行目からコンバイン番号を取得
        cellVal = ws.Cells(firstDataRow, j).Value
        If IsEmpty(cellVal) Or cellVal = "" Then GoTo NextColumn
        If Not IsNumeric(cellVal) Then GoTo NextColumn
        combNum = CLng(cellVal)

        line = "Load comb " & combNum & " comb"
        hasData = False

        ' i行 = 荷重箇所行（firstDataRow+1 から lastRow）
        For i = firstDataRow + 1 To lastRow
            ' A列（firstDataCol）から荷重箇所番号を取得
            Dim loadCell As Variant
            loadCell = ws.Cells(i, firstDataCol).Value
            If IsEmpty(loadCell) Or loadCell = "" Then GoTo NextRow
            If Not IsNumeric(loadCell) Then GoTo NextRow
            loadNum = CLng(loadCell)

            ' 係数セル
            cellVal = ws.Cells(i, j).Value
            If IsEmpty(cellVal) Then GoTo NextRow
            If Not IsNumeric(cellVal) Then GoTo NextRow
            If CDbl(cellVal) = 0 Then GoTo NextRow

            line = line & " " & loadNum & " " & FormatValue(CDbl(cellVal))
            hasData = True
NextRow:
        Next i

        If hasData Then
            If result <> "" Then result = result & vbCrLf
            result = result & line
        End If
NextColumn:
    Next j

    GenerateCombText = result
End Function

' datファイルに保存（ANSI）
Public Sub SaveDatFile(content As String)
    Dim defaultName As String
    Dim defaultPath As String
    Dim savePath As Variant
    Dim fileNum As Integer

    defaultName = Left(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, ".") - 1) & "_comb.dat"
    defaultPath = ThisWorkbook.Path & "\" & defaultName

    savePath = Application.GetSaveAsFilename( _
        InitialFileName:=defaultPath, _
        FileFilter:="DATファイル (*.dat), *.dat", _
        Title:="保存先を選択してください")

    If savePath = False Then Exit Sub  ' キャンセル

    fileNum = FreeFile
    Open CStr(savePath) For Output As #fileNum
    Print #fileNum, content
    Close #fileNum

    MsgBox "保存しました: " & CStr(savePath), vbInformation
End Sub

' UserForm1を表示するエントリポイント
Public Sub ShowForm()
    UserForm1.Show
End Sub
