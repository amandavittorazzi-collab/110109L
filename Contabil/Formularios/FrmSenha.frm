VERSION 5.00
Begin VB.Form FrmSenha 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Contabil"
   ClientHeight    =   4335
   ClientLeft      =   540
   ClientTop       =   240
   ClientWidth     =   4785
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4335
   ScaleWidth      =   4785
   Begin VB.Frame Frame2 
      Height          =   2500
      Left            =   50
      TabIndex        =   2
      Top             =   1800
      Width           =   4700
      Begin VB.CommandButton CmdOk 
         Caption         =   "&Ok"
         Height          =   600
         Left            =   250
         Picture         =   "FrmSenha.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1395
         Width           =   2100
      End
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "&Cancelar"
         Height          =   600
         Left            =   2350
         Picture         =   "FrmSenha.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1395
         Width           =   2100
      End
      Begin VB.TextBox TxtServico 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1100
         TabIndex        =   8
         Top             =   940
         Width           =   3200
      End
      Begin VB.TextBox TxtUsuario 
         Height          =   315
         Left            =   1100
         TabIndex        =   4
         Top             =   315
         Width           =   3200
      End
      Begin VB.TextBox TxtSenha 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Left            =   1100
         PasswordChar    =   "*"
         TabIndex        =   6
         Top             =   630
         Width           =   3200
      End
      Begin VB.Line Line2 
         BorderColor     =   &H00E0E0E0&
         X1              =   20
         X2              =   4660
         Y1              =   2130
         Y2              =   2130
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         X1              =   20
         X2              =   4660
         Y1              =   2100
         Y2              =   2100
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "Melhor desempenho use a configuração 1024 X 768"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   435
         TabIndex        =   11
         Top             =   2190
         Width           =   3720
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "S&erviço :"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   255
         TabIndex        =   7
         Top             =   930
         Width           =   645
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Usuário : "
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   255
         TabIndex        =   3
         Top             =   315
         Width           =   690
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Senha   :"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   255
         TabIndex        =   5
         Top             =   630
         Width           =   645
      End
   End
   Begin VB.Label LblVersao 
      AutoSize        =   -1  'True
      Caption         =   "Controladoria"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   285
      Left            =   1500
      TabIndex        =   0
      Top             =   1140
      Width           =   1605
   End
   Begin VB.Label LblBanco 
      AutoSize        =   -1  'True
      Caption         =   "LblBanco"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   1770
      TabIndex        =   1
      Top             =   1500
      Visible         =   0   'False
      Width           =   1080
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   1095
      Left            =   90
      Picture         =   "FrmSenha.frx":0E1E
      Stretch         =   -1  'True
      Top             =   0
      Width           =   4575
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
   '****************************************************************************************************************************
   On Error Resume Next
   '****************************************************************************************************************************
   AtivarRegEdit
   '****************************************************************************************************************************
   Kill "C:\Linner\MapFReg.Bat"
   Kill "C:\Linner\MapFReg.Reg"
   '****************************************************************************************************************************
   On Error GoTo 0
   '****************************************************************************************************************************

   '****************************************************************************************************************************
   Move (Screen.Width - Width) / 2, (Screen.Height - Height) / 2 - 180
   '****************************************************************************************************************************
    Dim Tentativa As Integer
    Tentativa = 0
    
    On Error Resume Next
    Arq = "F:\Integrado\Linner\Mapear.Txt"
    Open Arq For Output As #1
    Print #1, "MAPEADO AS " + CStr(Time) + " HORAS"
    Close
    Arq = "F:\Integrado\Linner\Mapear.Txt"
    Open Arq For Input As #1
    Line Input #1, WW
    If InStr(WW, "MAPEADO") <> 0 Then
       Close
       GoTo 3000
    End If
    Close
500
    On Error GoTo 1000

    Move (Screen.Width - Width) / 2, (Screen.Height - Height) / 2 - 180
    Arq = "C:\Integrado\Mapear\MapF.Txt"
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        If InStr(WW, UCase("NET USE")) <> 0 Then
            MapF = WW
            Set Chamada = CreateObject("Wscript.Shell")
            Chamada.Run MapF, 0, 0
        End If
    Wend
    Close
1000
    Resume 3000
2000
    Tentativa = Tentativa + 1
    If Tentativa <= 3 Then Resume 500
    MsgBox "MAPEAMENTO NÃO EXISTE ..." + Chr(13) + Chr(13) + Left(MapF, InStr(MapF + "/", "/") - 1) + Chr(13) + Chr(13) + "Verifique C:\Integrado\Mapear\Mapf.Txt", vbCritical, "ATENÇÃO !!!"
    '****************************************************************************************************************************
    Clipboard.Clear
    Clipboard.SetText (MapF)
    '****************************************************************************************************************************
    End
3000
    On Error GoTo 2000
    Arq = "F:\Integrado\Linner\Mapear.Txt"
    Open Arq For Output As #1
    Print #1, "MAPEADO AS " + CStr(Time) + " HORAS"
    Close
4000
   '****************************************************************************************************************************
   On Error GoTo 0
   '****************************************************************************************************************************
    If AbrirLiberacao = True Then Unload Me
   '****************************************************************************************************************************
    VerifiqueServico
   '****************************************************************************************************************************
   If UsuarioBanco = "ORACLE" Then
      LblBanco = "ORACLE"
      LblBanco.ForeColor = &HFF&
      LblBanco.Visible = True
   End If
   If UsuarioBanco = "PG" Then
      LblBanco = "POSTGRE"
      LblBanco.ForeColor = &HE6B406
      LblBanco.Visible = True
   End If
   '****************************************************************************************************************************
   If ArquivExiste("D:\Programas_VB\Integrado\Geral\Menu\Menu.vbp") Then
      TxtUsuario = "LINNER"
      TxtSenha = "LINCNX"
   End If
   '****************************************************************************************************************************
   On Error GoTo 5000
   '****************************************************************************************************************************
   If ArquivExiste("C:\LINNER\Libera.Sen") Then
       Open "C:\LINNER\Libera.Sen" For Input As #100
       Line Input #100, WW: FrmSenha.TxtUsuario = WW
       Line Input #100, WW: FrmSenha.TxtSenha = WW
       Line Input #100, WW: FrmSenha.TxtServico = WW
       Line Input #100, WW: UsuarioSenha = WW
       Line Input #100, WW: UsuarioLinner = WW
       Close 100
       SenhaOracle = UCase(FrmSenha.TxtSenha)
       UsuarioOracle = UCase(FrmSenha.TxtUsuario)
       ServicoOracle = FrmSenha.TxtServico
       MenuOracle = True
       Desenvolvimento = False
       If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Livro\Livro.Vbp")) Then
          Kill "C:\LINNER\Libera.Sen"
       Else
          Desenvolvimento = True
       End If
       Main
       Unload Me
       Exit Sub
   End If
   '****************************************************************************************************************************
5000
    '****************************************************************************************************************************
    Close
    '****************************************************************************************************************************
End Sub
Private Sub AtivarRegEdit()
    Dim OkMapF As Boolean
    '****************************************************************************************************************************
    OkMapF = False
    If Dir$("C:\Linner\MapFReg.Txt") <> "" Or Dir$("D:\Programas_VB\Integrado\Geral\Menu\Menu.vbp") <> "" Then
       OkMapF = True
    End If
    '****************************************************************************************************************************
    If OkMapF = False Then
        '************************************************************************************************************************
        Me.Hide
        '************************************************************************************************************************
             Ms = "O sistema Linner irá configurar o RegEdit" + Chr(13)
        Ms = Ms + "deste equipamento e o Windows perguntará" + Chr(13)
        Ms = Ms + "se esta operação é confiável." + Chr(13) + Chr(13)
        Ms = Ms + "Responda SIM na próxima pergunta pois" + Chr(13)
        Ms = Ms + "isto não trará nenhum dano a configuração" + Chr(13)
        Ms = Ms + "do equipamento ." + Chr(13) + Chr(13)
        Ms = Ms + "OBRIGADO ..."
        MsgBox Ms, vbInformation, "ATENÇÃO !!!"
        '************************************************************************************************************************
        Open "C:\Linner\MapF.Reg" For Output As #1
        Print #1, "Windows Registry Editor Version 5.00"
        Print #1, "[HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System]"
        Print #1, Chr(34) + "EnableLinkedConnections" + Chr(34) + "=dword:00000001"
        Close
        '************************************************************************************************************************
        Open "C:\Linner\MapFReg.Bat" For Output As #1
        Print #1, "C:\Linner\MapF.Reg"
        Print #1, "DEL C:\Linner\MapF.Reg"
        Print #1, Chr(34) + App.Path + "\Menu.Exe" + Chr(34)
        Print #1, "EXIT"
        Close
        '************************************************************************************************************************
        Set Chamada = CreateObject("Wscript.Shell")
        Chamada.Run "C:\Linner\MapFReg.Bat", 0, 0
        '************************************************************************************************************************
        Open "C:\Linner\MapFReg.Txt" For Output As #1
        Print #1, "AJUSTADO EM " + Format(Date, "DD/MM/YYYY") + "-" + CStr(Time) + " HS"
        Close
        '************************************************************************************************************************
        End
        '************************************************************************************************************************
   End If
End Sub
Private Sub CmdOK_Click()
    UsuarioSenha = UCase(TxtSenha.Text)
    UsuarioLinner = UCase(TxtUsuario.Text)
    ServicoOracle = TxtServico.Text
    FecharLiberacao (Ativar)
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
    If KeyAscii = 13 Then KeyAscii = 0: CmdOK_Click: Exit Sub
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





