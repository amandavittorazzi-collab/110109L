VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmReadMe 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impressão de Arquivos"
   ClientHeight    =   6405
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11505
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmReadme.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11245
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
      Begin VB.TextBox TxtColunas 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   9030
         TabIndex        =   13
         Text            =   "120"
         Top             =   1590
         Width           =   435
      End
      Begin VB.CommandButton CmdNotePadInv 
         Caption         =   "&NotePad 130_Colunas"
         Height          =   700
         Left            =   9000
         Picture         =   "FrmReadme.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1150
         Width           =   1200
      End
      Begin VB.CommandButton CmdWordPad 
         Caption         =   "&WordPad"
         Height          =   580
         Left            =   10200
         Picture         =   "FrmReadme.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   740
         Width           =   1200
      End
      Begin VB.CommandButton CmdNotePad 
         Caption         =   "&NotePad"
         Height          =   580
         Left            =   10200
         Picture         =   "FrmReadme.frx":0B8C
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   160
         Width           =   1200
      End
      Begin VB.TextBox TxtVias 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   7110
         TabIndex        =   12
         Top             =   1350
         Width           =   645
      End
      Begin VB.CommandButton CmdEditar 
         Caption         =   "&Editar o Arquivo"
         Height          =   1700
         Left            =   7800
         Picture         =   "FrmReadme.frx":0CD6
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   160
         Width           =   1200
      End
      Begin VB.CommandButton CmdSeleciona 
         Caption         =   "&Cadastro de Impressora"
         Height          =   990
         Left            =   9000
         Picture         =   "FrmReadme.frx":0FE0
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   160
         Width           =   1200
      End
      Begin VB.TextBox TxtVideo 
         BackColor       =   &H00E3FDFB&
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000006&
         Height          =   4485
         Left            =   100
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   3
         Text            =   "FrmReadme.frx":12EA
         Top             =   1860
         Width           =   11300
      End
      Begin VB.ListBox Lista 
         BackColor       =   &H00E3FDFB&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1500
         Left            =   105
         Sorted          =   -1  'True
         TabIndex        =   2
         Top             =   390
         Width           =   6450
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Não Imprimir"
         Height          =   540
         Left            =   10200
         Picture         =   "FrmReadme.frx":12F0
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "O cancelamento desta Impressão não Reverte possíveis atualizações de registros ocorrido neste processamento ..."
         Top             =   1320
         Width           =   1200
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&Imprimir"
         Height          =   1035
         Left            =   6600
         Picture         =   "FrmReadme.frx":187A
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   160
         Width           =   1200
      End
      Begin VB.Label Label1 
         Caption         =   "Num    de Vias"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Left            =   6660
         TabIndex        =   11
         Top             =   1290
         Width           =   345
      End
      Begin VB.Label LblImpressora 
         Alignment       =   2  'Center
         BackColor       =   &H0000FF00&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   120
         TabIndex        =   1
         Top             =   150
         Width           =   6450
      End
   End
End
Attribute VB_Name = "FrmReadMe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Arq As String
Dim Impressora As String
Dim Linha As Double
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (Screen.Width - Width) / 2, (Screen.Height - Height) / 2
    Arq = "C:\Linner\Video"
    Open Arq For Input As #1
    TxtVideo = ""
    TxtVias = "1"
    Linha = 0
    Screen.MousePointer = vbHourglass
    While Not (EOF(1))
        Line Input #1, WW
        If Linha <= 200 Then
            TxtVideo = TxtVideo + WW + vbCrLf
        End If
        Linha = Linha + 1
    Wend
    Close #1
    If Linha > 200 Then
       TxtVideo = TxtVideo + vbCrLf + vbCrLf
       TxtVideo = TxtVideo + "ATENÇÃO !!! EXIBIDO APENAS 200 LINHAS DE " + CStr(Linha) + " EXISTENTES ..."
    End If
    On Error GoTo 0
    Screen.MousePointer = 0
    Me.Show
    Lista.Clear
    LblImpressora = UCase("Selecione Impressora")
    LblImpressora.BackColor = &HFF&
    Arq = CaminhoRelatorio + "Printer.Txt"
    If ArquivExiste(Arq) Then
       Open Arq For Input As #1
       While Not (EOF(1))
        Line Input #1, WW
        Lista.AddItem (WW)
       Wend
       Close #1
    End If
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
    Exit Sub
End Sub
Private Sub CmdImpOK_Click()
    If Impressora = "" Then
        MsgBox "Selecione a Impressora ...", vbExclamation, "Atenção !!!"
        Lista.SetFocus
        Exit Sub
    End If
    Me.Hide
    Dim RetVal
    For A = 1 To Val(TxtVias)
        RetVal = Shell("C:\Linner\Printer.Bat", 0)
    Next A
    Unload Me
End Sub
Private Sub CmdNotePadInv_Click()
    LinNum = 0
    ColNum = 0
    Open "C:\Linner\Video" For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        LinNum = LinNum + 1
        If Len(WW) > ColNum Then ColNum = Len(WW)
    Wend
    Close #1
    Open "C:\Linner\VideoInv" For Output As #2
    Secao = 0
    For A = 1 To ColNum Step TxtColunas
        If Secao > 0 Then
            Print #2,
            Print #2,
        End If
        Secao = Secao + 1
        Print #2, CStr(Secao) + "a.Seção ..."
        Print #2,
        Print #2,
        Open "C:\Linner\Video" For Input As #1
        For B = 1 To LinNum
            Line Input #1, WW
            Print #2, Mid(WW, A, TxtColunas)
        Next B
        Close #1
    Next A
    Close #2
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "Notepad.Exe " + "C:\Linner\VideoInv", 1, 1

End Sub
Private Sub CmdNotepad_Click()
    Arq = "C:\Linner\Video"
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "Notepad.Exe " + Arq, 1, 1
End Sub
Private Sub CmdWordPad_Click()
    Okk = False
    If ArquivExiste("C:\Arquivos de programas\Windows NT\Acessórios\wordpad.exe") Then
       Okk = True: ArqOkk = "C:\Arquivos de programas\Windows NT\Acessórios\wordpad.exe"
       GoTo 1000
    End If
    If ArquivExiste("C:\windows\system32\wordpad.exe") Then
       Okk = True: ArqOkk = "C:\windows\system32\wordpad.exe"
       GoTo 1000
    End If
    If Okk = False Then
       MsgBox "O Arquivo WORDPAD.EXE deverá estar na pasta" + Chr(13) + Chr(13) + "C:\Arquivos de programas\Windows NT\Acessórios" + Chr(13) + Chr(13) + "ou na pasta C:\Windows\System32 ...", vbExclamation, "Atenção !!!"
       CmdNotepad_Click
       Exit Sub
    End If
1000
    Arq = "C:\Linner\Video"
    RetVal = Shell(ArqOkk + " " + Arq, vbMaximizedFocus)
End Sub
Private Sub CmdSeleciona_Click()
    Arq = CaminhoRelatorio + "Printer.Txt"
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "Notepad.Exe " + Arq, 1, 1
    Set Chamada = Nothing
    Lista.Clear
    LblImpressora = "Selecione Impressora"
    Arq = CaminhoRelatorio + "Printer.Txt"
    If ArquivExiste(Arq) Then
       Open Arq For Input As #1
       While Not (EOF(1))
        Line Input #1, WW
        Lista.AddItem (WW)
       Wend
       Close #1
    End If
    CmdImpOK.SetFocus
End Sub
Private Sub Lista_Click()
    Impressora = Lista
    LblImpressora = Impressora
    Arq = "C:\Linner\Printer.Bat"
    Open Arq For Output As #1
    Print #1, "@Echo Off"
    Print #1, "Type C:\Linner\Video > " + Impressora
    Close #1
    LblImpressora.BackColor = &HFF00&
    LblImpressora.ForeColor = &H0&
    Lista.ForeColor = &H8000000B
End Sub
Private Sub CmdEditar_Click()
    Arq = "C:\Linner\Video"
    Set Chamada = CreateObject("Wscript.Shell")
    Chamada.Run "Notepad.Exe " + Arq, 1, 1
    Set Chamada = Nothing
    Arq = "C:\Linner\Video"
    Open Arq For Input As #1
    TxtVideo = ""
    Linha = 0
    On Error GoTo 1000
    While Not (EOF(1))
        Line Input #1, WW
        TxtVideo = TxtVideo + WW + vbCrLf
        Linha = Linha + 1
        If Linha = 1000 Then GoTo 1000
    Wend
1000
    Close #1
    On Error GoTo 0
    CmdImpOK.SetFocus
End Sub
Private Sub TxtVias_GotFocus()
    TxtVias.SelStart = 0
    TxtVias.SelLength = Len(TxtVias)
    TxtVias.BackColor = &H80000016
End Sub
Private Sub TxtVias_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtVias_LostFocus()
    TxtVias.BackColor = &H80000005
End Sub
Private Sub TxtColunas_GotFocus()
    TxtColunas.SelStart = 0
    TxtColunas.SelLength = Len(TxtColunas)
    TxtColunas.BackColor = &H80000016
End Sub
Private Sub TxtColunas_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtColunas_LostFocus()
    TxtColunas.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If FocoCmbPoint = True Then
       FocoForm.Show
    End If
    FocoCmbPoint = False
End Sub

