' import_vba.vbs
' Excel VBAモジュールをxlsmファイルにインポートするスクリプト
' 使い方: cscript import_vba.vbs <xlsmファイルのフルパス>

Option Explicit

Dim xlApp, wb, vbProj
Dim xlsmPath, scriptDir

If WScript.Arguments.Count < 1 Then
    WScript.Echo "使い方: cscript import_vba.vbs <xlsmファイルのフルパス>"
    WScript.Quit 1
End If

xlsmPath = WScript.Arguments(0)
scriptDir = Left(WScript.ScriptFullName, InStrRev(WScript.ScriptFullName, "\"))

Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False
xlApp.DisplayAlerts = False

Set wb = xlApp.Workbooks.Open(xlsmPath)
Set vbProj = wb.VBProject

' 既存モジュール削除
Dim comp
For Each comp In vbProj.VBComponents
    If comp.Name = "Module1" Then
        vbProj.VBComponents.Remove comp
    End If
Next

' Module1インポート
vbProj.VBComponents.Import scriptDir & "Module1.bas"

' UserForm1インポート（既存フォームを削除してからインポート）
For Each comp In vbProj.VBComponents
    If comp.Name = "UserForm1" Then
        vbProj.VBComponents.Remove comp
    End If
Next
vbProj.VBComponents.Import scriptDir & "UserForm1.frm"

wb.Save
wb.Close

xlApp.Quit

WScript.Echo "インポート完了: " & xlsmPath
