VERSION 5.00
Begin VB.Form FrmSenha 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "AjustaM3"
   ClientHeight    =   1440
   ClientLeft      =   45
   ClientTop       =   240
   ClientWidth     =   6255
   DrawStyle       =   5  'Transparent
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmSenha.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1440
   ScaleWidth      =   6255
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame2 
      Height          =   1425
      Left            =   30
      TabIndex        =   0
      Top             =   -60
      Width           =   6165
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "&Cancelar"
         Height          =   400
         Left            =   4530
         TabIndex        =   8
         Top             =   780
         Width           =   1455
      End
      Begin VB.CommandButton CmdOk 
         Caption         =   "&Ok"
         Height          =   400
         Left            =   4530
         TabIndex        =   7
         Top             =   270
         Width           =   1455
      End
      Begin VB.TextBox TxtSenha 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1100
         PasswordChar    =   "*"
         TabIndex        =   4
         Top             =   630
         Width           =   3200
      End
      Begin VB.TextBox TxtUsuario 
         Height          =   315
         Left            =   1100
         TabIndex        =   2
         Top             =   315
         Width           =   3200
      End
      Begin VB.TextBox TxtServico 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1100
         TabIndex        =   6
         Top             =   940
         Width           =   3200
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Senha   :"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   255
         TabIndex        =   3
         Top             =   630
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Usuário : "
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   255
         TabIndex        =   1
         Top             =   315
         Width           =   690
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "S&erviço :"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   255
         TabIndex        =   5
         Top             =   930
         Width           =   645
      End
   End
End
Attribute VB_Name = "FrmSenha"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Msg
Dim Img%
Private Sub Form_Load()
    Move (Screen.Width - Width) / 2, (Screen.Height - Height) / 2 - 180
    If AbrirLiberacao = True Then Unload Me
End Sub
Private Sub CmdOk_Click()
    SenhaOracle = UCase(TxtSenha.Text)
    UsuarioOracle = UCase(TxtUsuario.Text)
    ServicoOracle = TxtServico.Text
    FecharLiberacao (Ativar)
    Open PastaLinner + "SEN" For Output As #1
    Print #1, TxtUsuario
    Print #1, TxtSenha
    Close #1
    Main
    Screen.MousePointer = 11
    Unload Me
    Screen.MousePointer = 0
End Sub
Private Sub Image1_Click()
    Dim iRet As Long
    iRet = ShellExecute(Me.hwnd, vbNullString, "http://www.linner.com.br", _
    vbNullString, "c:\", -1)
End Sub

Private Sub LblMenu_Click(Index As Integer)
    Dim iRet As Long
    iRet = ShellExecute(Me.hwnd, vbNullString, "http://www.linner.com.br", _
    vbNullString, "c:\", -1)

End Sub
Private Sub TxtSenha_GotFocus()
    TxtSenha.SelStart = 0
    TxtSenha.SelLength = Len(TxtSenha.Text)
End Sub
Private Sub TxtSenha_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0: CmdOk_Click: Exit Sub
    If KeyAscii = 27 Then
        Unload Me
    End If
End Sub
Private Sub TxtServico_GotFocus()
    TxtServico.SelStart = 0
    TxtServico.SelLength = Len(TxtServico.Text)
End Sub
Private Sub TxtServico_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 13 Then KeyAscii = 0: CmdOk.SetFocus: Exit Sub
    If KeyAscii = 27 Then
        Unload Me
    End If
End Sub
Private Sub TxtUsuario_GotFocus()
    TxtUsuario.SelStart = 0
    TxtUsuario.SelLength = Len(TxtUsuario.Text)
End Sub
Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 27 Then
        Unload Me
    End If
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
    End If
End Sub
Private Sub CmdCancelar_Click()
    End
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
    FecharLiberacao (Ativar)
End Sub







