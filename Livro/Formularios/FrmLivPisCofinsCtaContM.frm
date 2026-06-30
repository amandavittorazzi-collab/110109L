VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmLivPisCofinsCtaContM 
   Caption         =   "Cadastro de Contas Contábeis Bloco M"
   ClientHeight    =   6420
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivPisCofinsCtaContM.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11450
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4935
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   11115
         _ExtentX        =   19606
         _ExtentY        =   8705
         _Version        =   393216
         Tabs            =   4
         TabsPerRow      =   4
         TabHeight       =   520
         TabCaption(0)   =   "M400"
         TabPicture(0)   =   "FrmLivPisCofinsCtaContM.frx":030A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraM400"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "M410"
         TabPicture(1)   =   "FrmLivPisCofinsCtaContM.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraM410"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "M800"
         TabPicture(2)   =   "FrmLivPisCofinsCtaContM.frx":0342
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FraM800"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "M810"
         TabPicture(3)   =   "FrmLivPisCofinsCtaContM.frx":035E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FraM810"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         Begin VB.Frame FraM810 
            Height          =   4365
            Left            =   -74850
            TabIndex        =   31
            Top             =   350
            Width           =   10800
            Begin VB.TextBox TxtContaContabil810 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   19
               TabIndex        =   23
               Tag             =   "2"
               Top             =   1500
               Width           =   2280
            End
            Begin VB.TextBox TxtConta810 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   20
               TabIndex        =   26
               Tag             =   "2"
               Top             =   1900
               Width           =   2280
            End
            Begin VB.TextBox TxtContaDescricao810 
               Height          =   315
               Left            =   3700
               MaxLength       =   50
               TabIndex        =   27
               Tag             =   "2"
               Top             =   1900
               Width           =   7000
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   3
               Left            =   10150
               TabIndex        =   35
               ToolTipText     =   "EFETIVAR"
               Top             =   3750
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmLivPisCofinsCtaContM.frx":037A
            End
            Begin VB.Label LblM 
               AutoSize        =   -1  'True
               Caption         =   "M810"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   48
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00004000&
               Height          =   1110
               Index           =   3
               Left            =   300
               TabIndex        =   39
               Top             =   3195
               Width           =   2430
            End
            Begin VB.Label LblContaContabil810Descricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3700
               TabIndex        =   24
               Top             =   1500
               Width           =   7000
            End
            Begin VB.Label LblContaContabil810 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Left            =   100
               TabIndex        =   22
               Top             =   1500
               Width           =   1200
            End
            Begin VB.Label LblConta810 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Left            =   100
               TabIndex        =   25
               Top             =   1900
               Width           =   1125
            End
         End
         Begin VB.Frame FraM800 
            Height          =   4365
            Left            =   -74850
            TabIndex        =   30
            Top             =   350
            Width           =   10800
            Begin VB.TextBox TxtContaContabil800 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   19
               TabIndex        =   17
               Tag             =   "2"
               Top             =   1500
               Width           =   2280
            End
            Begin VB.TextBox TxtConta800 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   20
               TabIndex        =   20
               Tag             =   "2"
               Top             =   1900
               Width           =   2280
            End
            Begin VB.TextBox TxtContaDescricao800 
               Height          =   315
               Left            =   3700
               MaxLength       =   50
               TabIndex        =   21
               Tag             =   "2"
               Top             =   1900
               Width           =   7000
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   2
               Left            =   10150
               TabIndex        =   34
               ToolTipText     =   "EFETIVAR"
               Top             =   3750
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmLivPisCofinsCtaContM.frx":0C54
            End
            Begin VB.Label LblM 
               AutoSize        =   -1  'True
               Caption         =   "M800"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   48
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H0000C000&
               Height          =   1110
               Index           =   2
               Left            =   300
               TabIndex        =   38
               Top             =   3195
               Width           =   2430
            End
            Begin VB.Label LblContaContabil800Descricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3700
               TabIndex        =   18
               Top             =   1500
               Width           =   7000
            End
            Begin VB.Label LblContaContabil800 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Left            =   100
               TabIndex        =   16
               Top             =   1500
               Width           =   1200
            End
            Begin VB.Label LblConta800 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Left            =   100
               TabIndex        =   19
               Top             =   1900
               Width           =   1125
            End
         End
         Begin VB.Frame FraM410 
            Height          =   4365
            Left            =   -74850
            TabIndex        =   9
            Top             =   350
            Width           =   10800
            Begin VB.TextBox TxtContaContabil410 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   19
               TabIndex        =   11
               Tag             =   "2"
               Top             =   1500
               Width           =   2280
            End
            Begin VB.TextBox TxtConta410 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   20
               TabIndex        =   14
               Tag             =   "2"
               Top             =   1900
               Width           =   2280
            End
            Begin VB.TextBox TxtContaDescricao410 
               Height          =   315
               Left            =   3700
               MaxLength       =   50
               TabIndex        =   15
               Tag             =   "2"
               Top             =   1900
               Width           =   7000
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   1
               Left            =   10150
               TabIndex        =   33
               ToolTipText     =   "EFETIVAR"
               Top             =   3750
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmLivPisCofinsCtaContM.frx":152E
            End
            Begin VB.Label LblM 
               AutoSize        =   -1  'True
               Caption         =   "M410"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   48
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000080&
               Height          =   1110
               Index           =   1
               Left            =   300
               TabIndex        =   37
               Top             =   3195
               Width           =   2430
            End
            Begin VB.Label LblContaContabil410Descricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3700
               TabIndex        =   12
               Top             =   1500
               Width           =   7000
            End
            Begin VB.Label LblContaContabil410 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Left            =   100
               TabIndex        =   10
               Top             =   1500
               Width           =   1200
            End
            Begin VB.Label LblConta410 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Left            =   100
               TabIndex        =   13
               Top             =   1900
               Width           =   1125
            End
         End
         Begin VB.Frame FraM400 
            Height          =   4365
            Left            =   150
            TabIndex        =   2
            Top             =   350
            Width           =   10800
            Begin VB.TextBox TxtContaContabil400 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   19
               TabIndex        =   4
               Tag             =   "2"
               Top             =   1500
               Width           =   2280
            End
            Begin VB.TextBox TxtConta400 
               Alignment       =   2  'Center
               Height          =   315
               Left            =   1400
               MaxLength       =   20
               TabIndex        =   7
               Tag             =   "2"
               Top             =   1900
               Width           =   2280
            End
            Begin VB.TextBox TxtContaDescricao400 
               Height          =   315
               Left            =   3700
               MaxLength       =   50
               TabIndex        =   8
               Tag             =   "2"
               Top             =   1900
               Width           =   7000
            End
            Begin Threed.SSCommand CmdOkEfetivar 
               Height          =   540
               Index           =   0
               Left            =   10150
               TabIndex        =   32
               ToolTipText     =   "EFETIVAR"
               Top             =   3750
               Width           =   540
               _Version        =   65536
               _ExtentX        =   953
               _ExtentY        =   953
               _StockProps     =   78
               AutoSize        =   1
               Picture         =   "FrmLivPisCofinsCtaContM.frx":1E08
            End
            Begin VB.Label LblM 
               AutoSize        =   -1  'True
               Caption         =   "M400"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   48
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   1110
               Index           =   0
               Left            =   300
               TabIndex        =   36
               Top             =   3200
               Width           =   2430
            End
            Begin VB.Label LblContaContabil400Descricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   3700
               TabIndex        =   5
               Top             =   1500
               Width           =   7000
            End
            Begin VB.Label LblContaContabil400 
               AutoSize        =   -1  'True
               Caption         =   "&Cta.Referêncial :"
               Height          =   210
               Left            =   100
               TabIndex        =   3
               Top             =   1500
               Width           =   1200
            End
            Begin VB.Label LblConta400 
               AutoSize        =   -1  'True
               Caption         =   "&Conta Contábil :"
               Height          =   210
               Left            =   100
               TabIndex        =   6
               Top             =   1900
               Width           =   1125
            End
         End
      End
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   795
         Left            =   5700
         TabIndex        =   29
         ToolTipText     =   "Sair"
         Top             =   5300
         Width           =   5500
         _Version        =   65536
         _ExtentX        =   9701
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivPisCofinsCtaContM.frx":26E2
      End
      Begin Threed.SSCommand CmdGravarOk 
         Height          =   795
         Left            =   120
         TabIndex        =   28
         ToolTipText     =   "Gravar"
         Top             =   5300
         Width           =   5500
         _Version        =   65536
         _ExtentX        =   9701
         _ExtentY        =   1402
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivPisCofinsCtaContM.frx":29FC
      End
   End
End
Attribute VB_Name = "FrmLivPisCofinsCtaContM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '*************************************************************************************************************************************************************************************
    SQL = "SELECT * FROM LivPisCofinsCtaContM"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
       SQL = "INSERT INTO  LivPisCofinsCtaContM (ContaContabil400,ContaContabil410,ContaContabil800,ContaContabil810) VALUES('3.01.01.01.01.05','3.01.01.01.01.05','3.01.01.01.01.05','3.01.01.01.01.05')"
      AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '*************************************************************************************************************************************************************************************
    TabNavegacao.Tab = 0
    Ler_Tabela
    '*************************************************************************************************************************************************************************************
    Me.Show
    DoEvents
    '*************************************************************************************************************************************************************************************
    TxtContaContabil400.SetFocus
    '*************************************************************************************************************************************************************************************
End Sub
Private Sub Ler_Tabela()
    '*************************************************************************************************************************************************************************************
    SQL = " SELECT * FROM LivPisCofinsCtaContM"
    Set TblLivCfopAux = AbreTabela.SqlSELECT(SQL)
    '*************************************************************************************************************************************************************************************
    If Not (IsNull(TblLivCfopAux("ContaContabil400"))) Then TxtContaContabil400 = Trim(TblLivCfopAux("ContaContabil400")) Else TxtContaContabil400 = ""
    If Not (IsNull(TblLivCfopAux("Conta400"))) Then TxtConta400 = Trim(TblLivCfopAux("Conta400")) Else TxtConta400 = ""
    If Not (IsNull(TblLivCfopAux("ContaDescricao400"))) Then TxtContaDescricao400 = Trim(TblLivCfopAux("ContaDescricao400")) Else TxtContaDescricao400 = ""
    DescricaoContaContabil400
     '*************************************************************************************************************************************************************************************
    If Not (IsNull(TblLivCfopAux("ContaContabil410"))) Then TxtContaContabil410 = Trim(TblLivCfopAux("ContaContabil410")) Else TxtContaContabil410 = ""
    If Not (IsNull(TblLivCfopAux("Conta410"))) Then TxtConta410 = Trim(TblLivCfopAux("Conta410")) Else TxtConta410 = ""
    If Not (IsNull(TblLivCfopAux("ContaDescricao410"))) Then TxtContaDescricao410 = Trim(TblLivCfopAux("ContaDescricao410")) Else TxtContaDescricao410 = ""
    DescricaoContaContabil410
     '*************************************************************************************************************************************************************************************
    If Not (IsNull(TblLivCfopAux("ContaContabil800"))) Then TxtContaContabil800 = Trim(TblLivCfopAux("ContaContabil800")) Else TxtContaContabil800 = ""
    If Not (IsNull(TblLivCfopAux("Conta800"))) Then TxtConta800 = Trim(TblLivCfopAux("Conta800")) Else TxtConta800 = ""
    If Not (IsNull(TblLivCfopAux("ContaDescricao800"))) Then TxtContaDescricao800 = Trim(TblLivCfopAux("ContaDescricao800")) Else TxtContaDescricao800 = ""
    DescricaoContaContabil800
     '*************************************************************************************************************************************************************************************
    If Not (IsNull(TblLivCfopAux("ContaContabil810"))) Then TxtContaContabil810 = Trim(TblLivCfopAux("ContaContabil810")) Else TxtContaContabil810 = ""
    If Not (IsNull(TblLivCfopAux("Conta810"))) Then TxtConta810 = Trim(TblLivCfopAux("Conta810")) Else TxtConta810 = ""
    If Not (IsNull(TblLivCfopAux("ContaDescricao810"))) Then TxtContaDescricao810 = Trim(TblLivCfopAux("ContaDescricao810")) Else TxtContaDescricao810 = ""
    DescricaoContaContabil810
    '*************************************************************************************************************************************************************************************
    Set TblLivCfopAux = Nothing
    '*************************************************************************************************************************************************************************************
End Sub
Private Sub TxtContaContabil400_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaContabil400.SelStart = 0
    TxtContaContabil400.SelLength = Len(TxtContaContabil400)
    TxtContaContabil400.BackColor = &H80000016
End Sub
Private Sub TxtContaContabil400_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaContabil400 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtContaContabil400
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaContabil400_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaContabil400_LostFocus()
    TxtContaContabil400.BackColor = &H80000005
    MensStatusBar ""
    DescricaoContaContabil400
End Sub
Private Sub DescricaoContaContabil400()
    If TxtContaContabil400 = "" Then
       LblContaContabil400Descricao.Caption = ""
       Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtContaContabil400)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaContabil400Descricao.Caption = TblCons("Descricao")
    Else
        LblContaContabil400Descricao.Caption = ""
        If TxtContaContabil400 <> "" Then
            MsgBox "ContaContabil Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtContaContabil400 = ""
            TxtContaContabil400.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtConta400_GotFocus()
   'MensStatusBar "[F1]-Grid"
    TxtConta400.SelStart = 0
    TxtConta400.SelLength = Len(TxtConta)
    TxtConta400.BackColor = &H80000016
End Sub
Private Sub TxtConta400_KeyDown(KeyCode As Integer, Shift As Integer)
   'If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
   '    TxtConta = ""
   '    FocoPoint = True
   '    FGrid = True
   '    Set Foco = Me.TxtConta
   '    FrmGridContSpedEcfPlano.Show
   'End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta400_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta400_LostFocus()
    TxtConta400.BackColor = &H80000005
    MensStatusBar ""
    If Trim(TxtConta400) = "" Then
       TxtContaDescricao400 = ""
    End If
End Sub
Private Sub TxtContaDescricao400_GotFocus()
    TxtContaDescricao400.SelStart = 0
    TxtContaDescricao400.SelLength = Len(TxtContaDescricao400)
    TxtContaDescricao400.BackColor = &H80000016
End Sub
Private Sub TxtContaDescricao400_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}"
End Sub
Private Sub TxtContaDescricao400_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = TabNavegacao.Tab + 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao400_LostFocus()
    TxtContaDescricao400.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtContaContabil410_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaContabil410.SelStart = 0
    TxtContaContabil410.SelLength = Len(TxtContaContabil410)
    TxtContaContabil410.BackColor = &H80000016
End Sub
Private Sub TxtContaContabil410_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaContabil410 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtContaContabil410
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = TabNavegacao.Tab - 1: Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaContabil410_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaContabil410_LostFocus()
    TxtContaContabil410.BackColor = &H80000005
    MensStatusBar ""
    DescricaoContaContabil410
End Sub
Private Sub DescricaoContaContabil410()
    If TxtContaContabil410 = "" Then
       LblContaContabil410Descricao.Caption = ""
       Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtContaContabil410)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaContabil410Descricao.Caption = TblCons("Descricao")
    Else
        LblContaContabil410Descricao.Caption = ""
        If TxtContaContabil410 <> "" Then
            MsgBox "ContaContabil Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtContaContabil410 = ""
            TxtContaContabil410.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtConta410_GotFocus()
   'MensStatusBar "[F1]-Grid"
    TxtConta410.SelStart = 0
    TxtConta410.SelLength = Len(TxtConta)
    TxtConta410.BackColor = &H80000016
End Sub
Private Sub TxtConta410_KeyDown(KeyCode As Integer, Shift As Integer)
   'If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
   '    TxtConta = ""
   '    FocoPoint = True
   '    FGrid = True
   '    Set Foco = Me.TxtConta
   '    FrmGridContSpedEcfPlano.Show
   'End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta410_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
       Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta410_LostFocus()
    TxtConta410.BackColor = &H80000005
    MensStatusBar ""
    If Trim(TxtConta410) = "" Then
       TxtContaDescricao410 = ""
    End If
End Sub
Private Sub TxtContaDescricao410_GotFocus()
    TxtContaDescricao410.SelStart = 0
    TxtContaDescricao410.SelLength = Len(TxtContaDescricao410)
    TxtContaDescricao410.BackColor = &H80000016
End Sub
Private Sub TxtContaDescricao410_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}"
End Sub
Private Sub TxtContaDescricao410_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = TabNavegacao.Tab + 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao410_LostFocus()
    TxtContaDescricao410.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtContaContabil800_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaContabil800.SelStart = 0
    TxtContaContabil800.SelLength = Len(TxtContaContabil800)
    TxtContaContabil800.BackColor = &H80000016
End Sub
Private Sub TxtContaContabil800_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaContabil800 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtContaContabil800
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = TabNavegacao.Tab - 1: Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaContabil800_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaContabil800_LostFocus()
    TxtContaContabil800.BackColor = &H80000005
    MensStatusBar ""
    DescricaoContaContabil800
End Sub
Private Sub DescricaoContaContabil800()
    If TxtContaContabil800 = "" Then
       LblContaContabil800Descricao.Caption = ""
       Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtContaContabil800)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaContabil800Descricao.Caption = TblCons("Descricao")
    Else
        LblContaContabil800Descricao.Caption = ""
        If TxtContaContabil800 <> "" Then
            MsgBox "ContaContabil Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtContaContabil800 = ""
            TxtContaContabil800.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtConta800_GotFocus()
   'MensStatusBar "[F1]-Grid"
    TxtConta800.SelStart = 0
    TxtConta800.SelLength = Len(TxtConta)
    TxtConta800.BackColor = &H80000016
End Sub
Private Sub TxtConta800_KeyDown(KeyCode As Integer, Shift As Integer)
   'If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
   '    TxtConta = ""
   '    FocoPoint = True
   '    FGrid = True
   '    Set Foco = Me.TxtConta
   '    FrmGridContSpedEcfPlano.Show
   'End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta800_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
       Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta800_LostFocus()
    TxtConta800.BackColor = &H80000005
    MensStatusBar ""
    If Trim(TxtConta800) = "" Then
       TxtContaDescricao800 = ""
    End If
End Sub
Private Sub TxtContaDescricao800_GotFocus()
    TxtContaDescricao800.SelStart = 0
    TxtContaDescricao800.SelLength = Len(TxtContaDescricao800)
    TxtContaDescricao800.BackColor = &H80000016
End Sub
Private Sub TxtContaDescricao800_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then TabNavegacao.Tab = TabNavegacao.Tab + 1: Sendkeys "{TAB}"
End Sub
Private Sub TxtContaDescricao800_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        TabNavegacao.Tab = TabNavegacao.Tab + 1
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao800_LostFocus()
    TxtContaDescricao800.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub TxtContaContabil810_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaContabil810.SelStart = 0
    TxtContaContabil810.SelLength = Len(TxtContaContabil810)
    TxtContaContabil810.BackColor = &H80000016
End Sub
Private Sub TxtContaContabil810_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaContabil810 = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtContaContabil810
        FrmGridContSpedEcfPlano.Show
    End If
    If KeyCode = vbKeyUp Then TabNavegacao.Tab = TabNavegacao.Tab - 1: Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaContabil810_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaContabil810_LostFocus()
    TxtContaContabil810.BackColor = &H80000005
    MensStatusBar ""
    DescricaoContaContabil810
End Sub
Private Sub DescricaoContaContabil810()
    If TxtContaContabil810 = "" Then
       LblContaContabil810Descricao.Caption = ""
       Exit Sub
    End If
    On Error Resume Next
    SQL = "SELECT * FROM ContSpedEcfPlano WHERE Classificacao = " + MSqlStr(TxtContaContabil810)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaContabil810Descricao.Caption = TblCons("Descricao")
    Else
        LblContaContabil810Descricao.Caption = ""
        If TxtContaContabil810 <> "" Then
            MsgBox "ContaContabil Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtContaContabil810 = ""
            TxtContaContabil810.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtConta810_GotFocus()
   'MensStatusBar "[F1]-Grid"
    TxtConta810.SelStart = 0
    TxtConta810.SelLength = Len(TxtConta)
    TxtConta810.BackColor = &H80000016
End Sub
Private Sub TxtConta810_KeyDown(KeyCode As Integer, Shift As Integer)
   'If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
   '    TxtConta = ""
   '    FocoPoint = True
   '    FGrid = True
   '    Set Foco = Me.TxtConta
   '    FrmGridContSpedEcfPlano.Show
   'End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta810_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
       Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        
        Sendkeys "{TAB}"
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta810_LostFocus()
    TxtConta810.BackColor = &H80000005
    MensStatusBar ""
    If Trim(TxtConta810) = "" Then
       TxtContaDescricao810 = ""
    End If
End Sub
Private Sub TxtContaDescricao810_GotFocus()
    TxtContaDescricao810.SelStart = 0
    TxtContaDescricao810.SelLength = Len(TxtContaDescricao810)
    TxtContaDescricao810.BackColor = &H80000016
End Sub
Private Sub TxtContaDescricao810_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then CmdGravarOk.SetFocus
End Sub
Private Sub TxtContaDescricao810_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then Exit Sub
    If KeyAscii = Asc("-") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        CmdGravarOk.SetFocus
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtContaDescricao810_LostFocus()
    TxtContaDescricao810.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub CmdOkEfetivar_Click(Index As Integer)
    CmdGravarOk.SetFocus
End Sub
Private Sub CmdGravarOk_Click()
    '*************************************************************************************************************************************************************************************
    If TxtConta400 <> "" And TxtContaDescricao400 = "" Then TabNavegacao.Tab = 0: TxtContaDescricao400.SetFocus: Exit Sub
    If TxtConta410 <> "" And TxtContaDescricao410 = "" Then TabNavegacao.Tab = 1: TxtContaDescricao410.SetFocus: Exit Sub
    If TxtConta800 <> "" And TxtContaDescricao800 = "" Then TabNavegacao.Tab = 2: TxtContaDescricao800.SetFocus: Exit Sub
    If TxtConta410 <> "" And TxtContaDescricao810 = "" Then TabNavegacao.Tab = 3: TxtContaDescricao810.SetFocus: Exit Sub
    '*************************************************************************************************************************************************************************************
    SQL = "DELETE LivPisCofinsCtaContM"
    AbreTabela.SqlSELECT (SQL)
    '*************************************************************************************************************************************************************************************
    SQL = "INSERT INTO   LivPisCofinsCtaContM (" + Chr(13)
    SQL = SQL + " ContaContabil400 ," + Chr(13)
    SQL = SQL + " Conta400 ," + Chr(13)
    SQL = SQL + " ContaDescricao400 ," + Chr(13)
    SQL = SQL + " ContaContabil410 ," + Chr(13)
    SQL = SQL + " Conta410 ," + Chr(13)
    SQL = SQL + " ContaDescricao410 ," + Chr(13)
    SQL = SQL + " ContaContabil800 ," + Chr(13)
    SQL = SQL + " Conta800 ," + Chr(13)
    SQL = SQL + " ContaDescricao800 ," + Chr(13)
    SQL = SQL + " ContaContabil810 ," + Chr(13)
    SQL = SQL + " Conta810 ," + Chr(13)
    SQL = SQL + " ContaDescricao810 )" + Chr(13)
    SQL = SQL + " VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TxtContaContabil400) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtConta400) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtContaDescricao400) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtContaContabil410) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtConta410) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtContaDescricao410) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtContaContabil800) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtConta800) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtContaDescricao800) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtContaContabil810) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtConta810) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtContaDescricao810) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


