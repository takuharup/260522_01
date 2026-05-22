Attribute VB_Name = "Module1"
Option Explicit

Public Function FormatValue(v As Double) As String
    FormatValue = Format(v, "0.##########")
End Function

Public Function GenerateCombText() As String
    Dim ws As Worksheet
    Dim ur As Range
    Dim lastRow As Long, lastCol As Long
    Dim firstDataRow As Long, firstDataCol As Long
    Dim i As Long, j As Long
    Dim combNum As Long, loadNum As Long
    Dim cellVal As Variant
    Dim loadCell As Variant
    Dim line As String
    Dim result As String
    Dim hasData As Boolean

    Set ws = ThisWorkbook.Sheets("Sheet1")
    Set ur = ws.UsedRange

    firstDataRow = ur.Row
    firstDataCol = ur.Column
    lastRow = firstDataRow + ur.Rows.Count - 1
    lastCol = firstDataCol + ur.Columns.Count - 1

    If ur.Rows.Count < 2 Or ur.Columns.Count < 2 Then
        GenerateCombText = ""
        Exit Function
    End If

    result = ""

    For j = firstDataCol + 1 To lastCol
        cellVal = ws.Cells(firstDataRow, j).Value
        If Not IsEmpty(cellVal) And cellVal <> "" And IsNumeric(cellVal) Then
            combNum = CLng(cellVal)
            line = "Load comb " & combNum & " comb"
            hasData = False

            For i = firstDataRow + 1 To lastRow
                loadCell = ws.Cells(i, firstDataCol).Value
                If Not IsEmpty(loadCell) And loadCell <> "" And IsNumeric(loadCell) Then
                    loadNum = CLng(loadCell)
                    cellVal = ws.Cells(i, j).Value
                    If Not IsEmpty(cellVal) And IsNumeric(cellVal) Then
                        If CDbl(cellVal) <> 0 Then
                            line = line & " " & loadNum & " " & FormatValue(CDbl(cellVal))
                            hasData = True
                        End If
                    End If
                End If
            Next i

            If hasData Then
                If result <> "" Then result = result & vbCrLf
                result = result & line
            End If
        End If
    Next j

    GenerateCombText = result
End Function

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

    If savePath = False Then Exit Sub

    fileNum = FreeFile
    Open CStr(savePath) For Output As #fileNum
    Print #fileNum, content
    Close #fileNum

    MsgBox "保存しました: " & CStr(savePath), vbInformation
End Sub

Public Sub ShowForm()
    UserForm1.Show
End Sub

' UserForm1をコードで生成する（初回のみ実行）
Public Sub CreateUserForm()
    Dim vbp As Object
    Dim frm As Object
    Dim ctrl As Object
    Dim code As String

    Set vbp = ThisWorkbook.VBProject

    On Error Resume Next
    vbp.VBComponents.Remove vbp.VBComponents("UserForm1")
    On Error GoTo 0

    Set frm = vbp.VBComponents.Add(3)
    frm.Name = "UserForm1"

    frm.Designer.Caption = "荷重組合せ dat 出力"

    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblTemplate", True)
    With ctrl
        .Caption = "雛形選択:"
        .Left = 6
        .Top = 9
        .Width = 48
        .Height = 12
    End With

    Set ctrl = frm.Designer.Controls.Add("Forms.ComboBox.1", "cmbTemplate", True)
    With ctrl
        .Left = 57
        .Top = 6
        .Width = 120
        .Height = 18
    End With

    Set ctrl = frm.Designer.Controls.Add("Forms.Label.1", "lblPreview", True)
    With ctrl
        .Caption = "プレビュー:"
        .Left = 6
        .Top = 30
        .Width = 54
        .Height = 12
    End With

    Set ctrl = frm.Designer.Controls.Add("Forms.TextBox.1", "txtPreview", True)
    With ctrl
        .Left = 6
        .Top = 45
        .Width = 438
        .Height = 252
        .MultiLine = True
        .ScrollBars = 3
        .Locked = True
        .Font.Name = "Courier New"
        .Font.Size = 9
    End With

    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "btnPreview", True)
    With ctrl
        .Caption = "プレビュー更新"
        .Left = 6
        .Top = 306
        .Width = 90
        .Height = 24
    End With

    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "btnCreate", True)
    With ctrl
        .Caption = "ファイル作成"
        .Left = 102
        .Top = 306
        .Width = 90
        .Height = 24
    End With

    Set ctrl = frm.Designer.Controls.Add("Forms.CommandButton.1", "btnCancel", True)
    With ctrl
        .Caption = "閉じる"
        .Left = 198
        .Top = 306
        .Width = 60
        .Height = 24
    End With

    If frm.CodeModule.CountOfLines > 0 Then
        frm.CodeModule.DeleteLines 1, frm.CodeModule.CountOfLines
    End If

    code = ""
    code = code & "Option Explicit" & vbCrLf
    code = code & "" & vbCrLf
    code = code & "Private Sub UserForm_Initialize()" & vbCrLf
    code = code & "    Me.Width = 450" & vbCrLf
    code = code & "    Me.Height = 370" & vbCrLf
    code = code & "    cmbTemplate.AddItem ""STRUDL dat""" & vbCrLf
    code = code & "    cmbTemplate.ListIndex = 0" & vbCrLf
    code = code & "    Call RefreshPreview" & vbCrLf
    code = code & "End Sub" & vbCrLf
    code = code & "" & vbCrLf
    code = code & "Private Sub RefreshPreview()" & vbCrLf
    code = code & "    Dim content As String" & vbCrLf
    code = code & "    content = GenerateCombText()" & vbCrLf
    code = code & "    If content = """" Then" & vbCrLf
    code = code & "        txtPreview.Value = ""(データが見つかりません)""" & vbCrLf
    code = code & "    Else" & vbCrLf
    code = code & "        txtPreview.Value = content" & vbCrLf
    code = code & "    End If" & vbCrLf
    code = code & "End Sub" & vbCrLf
    code = code & "" & vbCrLf
    code = code & "Private Sub btnPreview_Click()" & vbCrLf
    code = code & "    Call RefreshPreview" & vbCrLf
    code = code & "End Sub" & vbCrLf
    code = code & "" & vbCrLf
    code = code & "Private Sub btnCreate_Click()" & vbCrLf
    code = code & "    Dim content As String" & vbCrLf
    code = code & "    content = GenerateCombText()" & vbCrLf
    code = code & "    If content = """" Then" & vbCrLf
    code = code & "        MsgBox ""データが見つかりません。Sheet1のデータを確認してください。"", vbExclamation" & vbCrLf
    code = code & "        Exit Sub" & vbCrLf
    code = code & "    End If" & vbCrLf
    code = code & "    Call SaveDatFile(content)" & vbCrLf
    code = code & "End Sub" & vbCrLf
    code = code & "" & vbCrLf
    code = code & "Private Sub btnCancel_Click()" & vbCrLf
    code = code & "    Unload Me" & vbCrLf
    code = code & "End Sub" & vbCrLf

    frm.CodeModule.AddFromString code

    MsgBox "UserForm1を作成しました。", vbInformation
End Sub
