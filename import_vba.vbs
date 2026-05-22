' import_vba.vbs
' Usage: cscript import_vba.vbs <full path to xlsm file>

Option Explicit

Dim xlApp
Dim wb
Dim vbProj
Dim xlsmPath
Dim scriptDir

If WScript.Arguments.Count < 1 Then
    WScript.Echo "Usage: cscript import_vba.vbs <xlsm-file-path>"
    WScript.Quit 1
End If

xlsmPath = WScript.Arguments(0)
scriptDir = Left(WScript.ScriptFullName, InStrRev(WScript.ScriptFullName, "\"))

Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False
xlApp.DisplayAlerts = False

Set wb = xlApp.Workbooks.Open(xlsmPath)
Set vbProj = wb.VBProject

' Remove existing components by name (no For Each + Remove = no iterator error)
On Error Resume Next
vbProj.VBComponents.Remove vbProj.VBComponents("Module1")
vbProj.VBComponents.Remove vbProj.VBComponents("UserForm1")
Err.Clear
On Error GoTo 0

vbProj.VBComponents.Import scriptDir & "Module1.bas"
vbProj.VBComponents.Import scriptDir & "UserForm1.frm"

wb.Save
wb.Close

xlApp.Quit

WScript.Echo "Done: " & xlsmPath
