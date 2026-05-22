VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1
   Caption         =   "荷重組合せ dat 出力"
   ClientHeight    =   7560
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9720
   OleObjectBlob   =   "UserForm1.frx":0000
   StartUpPosition =   1
   Begin MSForms.ComboBox cmbTemplate
      Height          =   300
      Left            =   1080
      TabIndex        =   0
      Top             =   120
      Width           =   2280
   End
   Begin MSForms.TextBox txtPreview
      Height          =   4680
      Left            =   120
      ScrollBars      =   3
      TabIndex        =   1
      Top             =   720
      Width           =   9480
   End
   Begin MSForms.CommandButton btnPreview
      Caption         =   "プレビュー更新"
      Height          =   420
      Left            =   120
      TabIndex        =   2
      Top             =   5520
      Width           =   2160
   End
   Begin MSForms.CommandButton btnCreate
      Caption         =   "ファイル作成"
      Height          =   420
      Left            =   2400
      TabIndex        =   3
      Top             =   5520
      Width           =   2160
   End
   Begin MSForms.CommandButton btnCancel
      Caption         =   "閉じる"
      Height          =   420
      Left            =   4680
      TabIndex        =   4
      Top             =   5520
      Width           =   1440
   End
   Begin MSForms.Label lblTemplate
      Caption         =   "雛形選択:"
      Height          =   240
      Left            =   120
      Top             =   165
      Width           =   960
   End
   Begin MSForms.Label lblPreview
      Caption         =   "プレビュー:"
      Height          =   240
      Left            =   120
      Top             =   480
      Width           =   960
   End
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    cmbTemplate.AddItem "STRUDL dat"
    cmbTemplate.ListIndex = 0

    With txtPreview
        .MultiLine = True
        .ScrollBars = fmScrollBarsBoth
        .Locked = True
        .Font.Name = "Courier New"
        .Font.Size = 9
    End With

    Call RefreshPreview
End Sub

Private Sub RefreshPreview()
    Dim content As String
    content = GenerateCombText()
    If content = "" Then
        txtPreview.Value = "(データが見つかりません)"
    Else
        txtPreview.Value = content
    End If
End Sub

Private Sub btnPreview_Click()
    Call RefreshPreview
End Sub

Private Sub btnCreate_Click()
    Dim content As String
    content = GenerateCombText()
    If content = "" Then
        MsgBox "データが見つかりません。Sheet1のデータを確認してください。", vbExclamation
        Exit Sub
    End If
    Call SaveDatFile(content)
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
