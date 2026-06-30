VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadBanco 
   Caption         =   "Cadastro de Bancos"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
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
   Icon            =   "FrmCadBanco.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   60
      TabIndex        =   0
      Top             =   360
      Width           =   11355
      Begin VB.TextBox TxtPadraoConta 
         Height          =   285
         Left            =   1455
         MaxLength       =   20
         TabIndex        =   31
         Top             =   3540
         Width           =   1835
      End
      Begin VB.Frame FraGarantia 
         BackColor       =   &H0000FF00&
         BorderStyle     =   0  'None
         Height          =   1215
         Left            =   3150
         TabIndex        =   44
         Top             =   3810
         Width           =   4575
         Begin VB.TextBox TxtGarantia 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   2610
            TabIndex        =   49
            Top             =   750
            Width           =   1850
         End
         Begin VB.TextBox TxtGarantiaBanco 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   825
            MaxLength       =   8
            TabIndex        =   46
            Top             =   450
            Width           =   540
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H0000FF00&
            Caption         =   "Valor da Garantia :"
            Height          =   210
            Left            =   105
            TabIndex        =   50
            Top             =   750
            Width           =   1365
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H0000FF00&
            Caption         =   "&Banco"
            Height          =   210
            Left            =   105
            TabIndex        =   48
            Top             =   450
            Width           =   465
         End
         Begin VB.Label LblGarantiaBancoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1365
            TabIndex        =   47
            Top             =   450
            Width           =   3100
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H0000FF00&
            Caption         =   "Conta Garantida"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1230
            TabIndex        =   45
            Top             =   120
            Width           =   2325
         End
      End
      Begin VB.TextBox TxtEmpresa 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1455
         MaxLength       =   8
         TabIndex        =   9
         Top             =   1155
         Width           =   540
      End
      Begin VB.TextBox TxtSubGrupo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1455
         MaxLength       =   8
         TabIndex        =   15
         Top             =   1755
         Width           =   540
      End
      Begin VB.TextBox TxtGrupo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1455
         MaxLength       =   8
         TabIndex        =   12
         Top             =   1455
         Width           =   540
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1455
         MaxLength       =   3
         TabIndex        =   2
         Top             =   255
         Width           =   500
      End
      Begin VB.TextBox TxtBanco 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1455
         MaxLength       =   10
         TabIndex        =   4
         Top             =   555
         Width           =   1200
      End
      Begin VB.TextBox TxtNome 
         Height          =   285
         Left            =   1455
         MaxLength       =   30
         TabIndex        =   7
         Top             =   855
         Width           =   3575
      End
      Begin VB.TextBox TxtCep 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1455
         MaxLength       =   8
         TabIndex        =   18
         Top             =   2055
         Width           =   1023
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   285
         Left            =   1455
         MaxLength       =   50
         TabIndex        =   21
         Top             =   2355
         Width           =   5000
      End
      Begin VB.TextBox TxtNumero 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   7260
         MaxLength       =   6
         TabIndex        =   23
         Top             =   2355
         Width           =   791
      End
      Begin VB.TextBox TxtContato 
         Height          =   285
         Left            =   1455
         MaxLength       =   30
         TabIndex        =   25
         Top             =   2655
         Width           =   3575
      End
      Begin VB.TextBox TxtFuncao 
         Height          =   285
         Left            =   1455
         MaxLength       =   30
         TabIndex        =   27
         Top             =   2955
         Width           =   3575
      End
      Begin VB.TextBox TxtConta 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1455
         MaxLength       =   15
         TabIndex        =   29
         Top             =   3255
         Width           =   1835
      End
      Begin VB.TextBox TxtContabil 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1455
         MaxLength       =   13
         TabIndex        =   33
         Top             =   3855
         Width           =   1425
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   34
         Top             =   5100
         Width           =   11115
         _Version        =   65536
         _ExtentX        =   19288
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   35
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadBanco.frx":030A
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   36
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadBanco.frx":0A5C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   37
         Top             =   5160
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   688
         _Version        =   393216
         TickStyle       =   3
      End
      Begin Threed.SSCommand Proximo 
         Height          =   360
         Left            =   4020
         TabIndex        =   38
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadBanco.frx":11AE
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   39
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadBanco.frx":1900
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   40
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadBanco.frx":2052
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   41
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   42
         Top             =   5220
         Width           =   1000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   90
         Top             =   5400
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   10770
         Top             =   5310
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   9
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":25EC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":2908
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":2C24
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":2F40
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":381C
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":3B38
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":3F8C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":43E0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadBanco.frx":46FC
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10680
         TabIndex        =   51
         ToolTipText     =   "EFETIVAR"
         Top             =   4470
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadBanco.frx":4FD6
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H80000002&
         Caption         =   "PADRÕES DO SISTEMA"
         ForeColor       =   &H80000013&
         Height          =   195
         Left            =   8200
         TabIndex        =   53
         Top             =   1080
         Width           =   3000
      End
      Begin VB.Label LblBancoObrigatorio 
         BackColor       =   &H80000018&
         Caption         =   "LblBancoObrigatorio"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2865
         Left            =   8200
         TabIndex        =   52
         Top             =   1320
         Width           =   3000
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "&Padrão da Conta :"
         Height          =   210
         Left            =   90
         TabIndex        =   30
         Top             =   3540
         Width           =   1290
      End
      Begin VB.Label LblEmpresaDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1995
         TabIndex        =   10
         Top             =   1155
         Width           =   6045
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Empresa :"
         Height          =   210
         Left            =   90
         TabIndex        =   8
         Top             =   1155
         Width           =   720
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "&SubGrupo :"
         Height          =   210
         Left            =   90
         TabIndex        =   14
         Top             =   1755
         Width           =   825
      End
      Begin VB.Label LblSubGrupoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1995
         TabIndex        =   16
         Top             =   1755
         Width           =   6045
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Grupo :"
         Height          =   210
         Left            =   90
         TabIndex        =   11
         Top             =   1455
         Width           =   540
      End
      Begin VB.Label LblGrupoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1995
         TabIndex        =   13
         Top             =   1455
         Width           =   6045
      End
      Begin VB.Label LblCepDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2490
         TabIndex        =   19
         Top             =   2055
         Width           =   5550
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "<<<--- Informe BBB/AAAAA"
         ForeColor       =   &H000000FF&
         Height          =   210
         Left            =   2910
         TabIndex        =   5
         Top             =   555
         Width           =   2040
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Codigo :"
         Height          =   210
         Left            =   90
         TabIndex        =   1
         Top             =   255
         Width           =   585
      End
      Begin VB.Label LblCadBanco 
         AutoSize        =   -1  'True
         Caption         =   "&Banco/Agência  :"
         Height          =   210
         Left            =   90
         TabIndex        =   3
         Top             =   555
         Width           =   1245
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   90
         TabIndex        =   6
         Top             =   855
         Width           =   495
      End
      Begin VB.Label LblCep 
         AutoSize        =   -1  'True
         Caption         =   "C&ep :"
         Height          =   210
         Left            =   90
         TabIndex        =   17
         Top             =   2055
         Width           =   375
      End
      Begin VB.Label LblEndereco 
         AutoSize        =   -1  'True
         Caption         =   "En&dereço :"
         Height          =   210
         Left            =   90
         TabIndex        =   20
         Top             =   2355
         Width           =   780
      End
      Begin VB.Label LblNumero 
         AutoSize        =   -1  'True
         Caption         =   "&No :"
         Height          =   210
         Left            =   6690
         TabIndex        =   22
         Top             =   2355
         Width           =   285
      End
      Begin VB.Label LblContato 
         AutoSize        =   -1  'True
         Caption         =   "C&ontato :"
         Height          =   210
         Left            =   90
         TabIndex        =   24
         Top             =   2655
         Width           =   645
      End
      Begin VB.Label LblFuncao 
         AutoSize        =   -1  'True
         Caption         =   "&Função :"
         Height          =   210
         Left            =   90
         TabIndex        =   26
         Top             =   2955
         Width           =   630
      End
      Begin VB.Label LblConta 
         AutoSize        =   -1  'True
         Caption         =   "Con&ta :"
         Height          =   210
         Left            =   90
         TabIndex        =   28
         Top             =   3255
         Width           =   510
      End
      Begin VB.Label LblContabil 
         AutoSize        =   -1  'True
         Caption         =   "Cont&abil :"
         Height          =   210
         Left            =   90
         TabIndex        =   32
         Top             =   3855
         Width           =   660
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   43
      Top             =   0
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   635
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImlOpcoes"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   11
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdExcluir"
            Object.ToolTipText     =   "Excluir"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdAlterar"
            Object.ToolTipText     =   "Alterar"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdVerificar"
            Object.ToolTipText     =   "Verificar"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdConsultar"
            Object.ToolTipText     =   "Consultar"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGrid"
            Object.ToolTipText     =   "Grid"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdGarantia"
            Object.ToolTipText     =   "Conta Garantida"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCadBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Opcao As String
Dim TblCadBanco As Recordset
Dim TblCadBancoAux As Recordset
Dim Codigo As String
'*****************************************************************************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
    '*************************************************************************************************************************************************************************************
    LblBancoObrigatorio = ""
    LblBancoObrigatorio = LblBancoObrigatorio + "000-NÃO DEFINIDO                  EE:01" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "001/099-Banco CONTA MOVIMENTO     EE:??" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "100-CAIXA CENTRAL-MOVIMENTO GERAL EE:01" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "101/150-SUCESSIVAMENTE ...        EE:??" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "200-COFRE CENTRAL-MOVIMENTO GERAL EE:01" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "201/250-SUCESSIVAMENTE ...        EE:??" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "251-GUARDA VALORES(BRINKS/PROSEG) EE:01" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "501/550-SUCESSIVAMENTE ...        EE:??" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "900-CHEQUES PRE-DATADOS           EE:01" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "901-CHEQUES DEVOLVIDOS            EE:01" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "910-CARTÕES DE CREDITO            EE:01" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "920-CONTAS A RECEBER              EE:01" + vbCrLf
    LblBancoObrigatorio = LblBancoObrigatorio + "999-NÃO PAGAMENTO                 EE:01" + vbCrLf
    '*************************************************************************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de CadBancos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de CadBancos"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Dim Botoes As String
    Dim Forms As String
    Botoes = "08"
    Forms = UCase("CadBanco")
    Dim Botao(20) As String
    Dim PosBotao(20) As Integer
    Botao(1) = "Inclusão":               PosBotao(1) = 1
    Botao(2) = "Exclusão":               PosBotao(2) = 2
    Botao(3) = "Alteração":              PosBotao(3) = 3
    Botao(4) = "Verificar":              PosBotao(4) = 4
    Botao(5) = "Consultar":              PosBotao(5) = 5
    Botao(6) = "Grid de Consulta":       PosBotao(6) = 6
    Botao(7) = "Listagens":              PosBotao(7) = 7
    Botao(8) = "ContaGarantia":          PosBotao(8) = 9
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Forms + AspTip
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Botao = " + AspTip + Botoes + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        Set TblCons = Nothing
        SQL = " DELETE MnuBotao WHERE Programa= " + AspTip + Forms + AspTip
        AbreTabela.SqlSELECT (SQL)
        Ms = "ATENÇÃO !!!    SR(A).ADMINISTRADOR(A) DE ACESSO," + Chr(13) + Chr(13)
        Ms = Ms + "FAVOR VINCULAR  NOVAMENTE OS USUÁRIOS OS BOTÕES" + Chr(13) + Chr(13)
        Ms = Ms + "DO MÓDULO " + Forms + " ." + Chr(13) + Chr(13)
        Ms = Ms + "ESTA MENSAGEM NÃO SERÁ DADA NOVAMENTE ..." + Chr(13) + Chr(13)
        MsgBox Ms, vbExclamation, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Forms + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(Botoes)
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa , " + Chr(13)
            SQL = SQL + " Botao , " + Chr(13)
            SQL = SQL + " Nome ) " + Chr(13)
            SQL = SQL + " VALUES( " + Chr(13)
            SQL = SQL + AspTip + Forms + AspTip + ", " + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + ", " + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET " + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left(String(Val(Botoes), "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE  " + Chr(13)
        SQL = SQL + " Programa = " + AspTip + Forms + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " Programa = " + AspTip + Forms + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(Botoes)
        If Mid(TblCons("BotaoAcesso"), A, 1) <> "X" Then
            TlbOpcoes.Buttons(PosBotao(A)).Visible = False
            TlbOpcoes.Buttons(PosBotao(A)).Enabled = False
        Else
            TlbOpcoes.Buttons(PosBotao(A)).Visible = True
            TlbOpcoes.Buttons(PosBotao(A)).Enabled = True
        End If
    Next A
    TlbOpcoes.Buttons(11).Enabled = True
    BotaoGarantia = MNull(Mid(TblCons("BotaoAcesso"), 8, 1))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Gravar.Caption = ""
    Gravar.Visible = True
    Gravar.Enabled = False
    Gravar.Enabled = False
    Primeiro.Visible = False
    Anterior.Visible = False
    Proximo.Visible = False
    Ultimo.Visible = False
    Navega.Visible = False
    OptCodigo.Visible = False
    OptNome.Visible = False
    Opcao = ""
    MensStatusBar ""
    Limpa_Campos
    Desativa_Campos
    FraGarantia.Visible = False
    If BotaoGarantia = "X" Then
        FraGarantia.Visible = True
    End If
End Sub
Private Sub Desativa_Botao()
    TlbOpcoes.Buttons(1).Enabled = False
    TlbOpcoes.Buttons(2).Enabled = False
    TlbOpcoes.Buttons(3).Enabled = False
    TlbOpcoes.Buttons(4).Enabled = False
    TlbOpcoes.Buttons(5).Enabled = False
    TlbOpcoes.Buttons(6).Enabled = False
    TlbOpcoes.Buttons(7).Enabled = False
    TlbOpcoes.Buttons(9).Enabled = False
    TlbOpcoes.Buttons(11).Enabled = False
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    If Opcao = "G" Then
        TxtGarantiaBanco.Enabled = True
        TxtGarantia.Enabled = True
        Exit Sub
    End If
    TxtEmpresa.Enabled = True
    TxtBanco.Enabled = True
    TxtNome.Enabled = True
    TxtCep.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtContato.Enabled = True
    TxtFuncao.Enabled = True
    TxtConta.Enabled = True
    TxtPadraoConta.Enabled = True
    TxtContabil.Enabled = True
    TxtGrupo.Enabled = True
    TxtSubGrupo.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtEmpresa.Enabled = False
    TxtBanco.Enabled = False
    TxtNome.Enabled = False
    TxtCep.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtContato.Enabled = False
    TxtFuncao.Enabled = False
    TxtConta.Enabled = False
    TxtPadraoConta.Enabled = False
    TxtContabil.Enabled = False
    TxtGrupo.Enabled = False
    TxtSubGrupo.Enabled = False
    TxtGarantiaBanco.Enabled = False
    TxtGarantia.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadBanco WHERE Codigo = " + AspTip + TblCadBanco("Codigo") + AspTip
    Set TblCadBancoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadBancoAux("Codigo"))) Then TxtCodigo = Trim(TblCadBancoAux("Codigo")) Else TxtCodigo = ""
    If Not (IsNull(TblCadBancoAux("Empresa"))) Then TxtEmpresa = Trim(TblCadBancoAux("Empresa")) Else TxtEmpresa = ""
    If Not (IsNull(TblCadBancoAux("Banco"))) Then TxtBanco = Trim(TblCadBancoAux("Banco")) Else TxtBanco = ""
    If Not (IsNull(TblCadBancoAux("Nome"))) Then TxtNome = Trim(TblCadBancoAux("Nome")) Else TxtNome = ""
    If Not (IsNull(TblCadBancoAux("Cep"))) Then TxtCep = Trim(TblCadBancoAux("Cep")) Else TxtCep = ""
    If Not (IsNull(TblCadBancoAux("Endereco"))) Then TxtEndereco = Trim(TblCadBancoAux("Endereco")) Else TxtEndereco = ""
    If Not (IsNull(TblCadBancoAux("Numero"))) Then TxtNumero = Trim(TblCadBancoAux("Numero")) Else TxtNumero = ""
    If Not (IsNull(TblCadBancoAux("Contato"))) Then TxtContato = Trim(TblCadBancoAux("Contato")) Else TxtContato = ""
    If Not (IsNull(TblCadBancoAux("Funcao"))) Then TxtFuncao = Trim(TblCadBancoAux("Funcao")) Else TxtFuncao = ""
    If Not (IsNull(TblCadBancoAux("Conta"))) Then TxtConta = Trim(TblCadBancoAux("Conta")) Else TxtConta = ""
    If Not (IsNull(TblCadBancoAux("PadraoConta"))) Then TxtPadraoConta = Trim(TblCadBancoAux("PadraoConta")) Else TxtPadraoConta = ""
    If Not (IsNull(TblCadBancoAux("Contabil"))) Then TxtContabil = Trim(TblCadBancoAux("Contabil")) Else TxtContabil = ""
    If Not (IsNull(TblCadBancoAux("Grupo"))) Then TxtGrupo = Trim(TblCadBancoAux("Grupo")) Else TxtGrupo = ""
    If Not (IsNull(TblCadBancoAux("Subgrupo"))) Then TxtSubGrupo = Trim(TblCadBancoAux("Subgrupo")) Else TxtSubGrupo = ""
    If Not (IsNull(TblCadBancoAux("GarantiaBanco"))) Then TxtGarantiaBanco = Trim(TblCadBancoAux("GarantiaBanco")) Else TxtGarantiaBanco = ""
    If Not (IsNull(TblCadBancoAux("Garantia"))) Then MascTip = "999999999999#,##": MascCpo = TblCadBancoAux("Garantia"): Mascara: TxtGarantia = MascRet
    DescricaoEmpresa
    DescricaoCep
    DescricaoGrupo
    DescricaoSubGrupo
    DescricaoGarantiaBanco
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
    Dim Mult As Boolean
    Dim CpoTmp(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    If TxtGarantiaBanco = "" Then
        TxtGarantiaBanco = TxtBanco
        TxtGarantia = 0
    End If
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Empresa": CpoTxt(NCpo) = TxtEmpresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Banco": CpoTxt(NCpo) = TxtBanco: CpoMas(NCpo) = "A9"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cep": CpoTxt(NCpo) = TxtCep: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Endereco": CpoTxt(NCpo) = TxtEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Numero": CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Contato": CpoTxt(NCpo) = TxtContato: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Funcao": CpoTxt(NCpo) = TxtFuncao: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Conta": CpoTxt(NCpo) = TxtConta: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "PadraoConta": CpoTxt(NCpo) = TxtPadraoConta: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Contabil": CpoTxt(NCpo) = TxtContabil: CpoMas(NCpo) = "###########-#"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Grupo": CpoTxt(NCpo) = TxtGrupo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Subgrupo": CpoTxt(NCpo) = TxtSubGrupo: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "GarantiaBanco": CpoTxt(NCpo) = TxtGarantiaBanco: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Garantia": CpoTxt(NCpo) = TxtGarantia: CpoMas(NCpo) = "999999999999#.##"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE CadBanco WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
        '***************************************** MULTIUSUARIO *****************************************************************
        SQL = " SELECT MAX(Codigo) FROM CadBanco"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MaxCodigo = 0
        If Not (TblCons.EOF) Then MaxCodigo = TblCons(0)
        Set TblCons = Nothing
        '************************************************************************************************************************
        Mult = False
10
        SQL = " SELECT * FROM CadBanco WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            Set TblCons = Nothing
            Mult = True
            If MVal(TxtCodigo) < Val(MaxCodigo) Then TxtCodigo = MaxCodigo
            TxtCodigo = CStr(Val(TxtCodigo) + 1)
            MascTip = "###": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
            CpoTxt(1) = TxtCodigo
            GoTo 10
        End If
        Set TblCons = Nothing
        SQL = " INSERT INTO CadBanco(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + " VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(Trim(MascRet))
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = MSqlStr(CpoTxt(A))
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        If Mult = True Then MsgBox "Código Alterado ...", vbExclamation, "Atenção !!!"
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadBanco SET " + Chr(13)
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = MSqlStr(MascRet)
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = MSqlStr(Trim(CpoTxt(A)))
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                End If
                If A <> NCpo Then
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad + " ," + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = " + CpoDad
                End If
            Else
                If A <> NCpo Then
                    SQL = SQL + CpoTmp(A) + " = NULL , " + Chr(13)
                Else
                    SQL = SQL + CpoTmp(A) + " = NULL"
                End If
            End If
        Next A
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtEmpresa = ""
    TxtBanco = ""
    TxtNome = ""
    TxtCep = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtContato = ""
    TxtFuncao = ""
    TxtConta = ""
    TxtPadraoConta = ""
    TxtContabil = ""
    TxtGrupo = ""
    TxtSubGrupo = ""
    TxtGarantiaBanco = ""
    TxtGarantia = ""
    LblEmpresaDescricao.Caption = ""
    LblCepDescricao.Caption = ""
    LblGrupoDescricao.Caption = ""
    LblSubGrupoDescricao.Caption = ""
    LblGarantiaBancoDescricao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If TxtEmpresa = "" Then TxtEmpresa.SetFocus: Exit Sub
    If TxtGrupo = "" Then TxtGrupo.SetFocus: Exit Sub
    If TxtSubGrupo = "" Then TxtSubGrupo.SetFocus: Exit Sub
    '  If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    '  If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    '  If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
    '  If TxtContato = "" Then TxtContato.SetFocus: Exit Sub
    '  If TxtFuncao = "" Then TxtFuncao.SetFocus: Exit Sub
    '  If TxtConta = "" Then TxtConta.SetFocus: Exit Sub
    '  If TxtPadraoConta = "" Then TxtPadraoConta.SetFocus: Exit Sub
    If TxtContabil = "" Then TxtContabil.SetFocus: Exit Sub
    'If TxtGarantiaBanco = "" Then TxtGarantiaBanco.SetFocus: Exit Sub
    'If TxtGarantia = "" Then TxtGarantia.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub TlbOpcoes_ButtonClick(ByVal Button As MSComctlLib.Button)
    If Button.Key = "CmdIncluir" Then
        Opcao = "I"
        Desativa_Botao
        Gravar.Caption = "&Incluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdExcluir" Then
        Opcao = "E"
        Desativa_Botao
        Gravar.Caption = "&Excluir"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdAlterar" Then
        Opcao = "A"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdGarantia" Then
        Opcao = "G"
        Desativa_Botao
        Gravar.Caption = "&Alterar"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdVerificar" Then
        Opcao = "V"
        Desativa_Botao
        Gravar.Caption = "&Ok"
        Gravar.Enabled = False
        Ativa_Campos
        Limpa_Campos
        TxtCodigo.SetFocus
    End If
    If Button.Key = "CmdConsultar" Then
        On Error Resume Next
        CmdAtualizar.Visible = True
        Opcao = "C"
        Desativa_Botao
        Gravar.Visible = False
        Primeiro.Visible = True
        Anterior.Visible = True
        Proximo.Visible = True
        Ultimo.Visible = True
        OptCodigo.Visible = True
        OptNome.Visible = True
        Navega.Visible = True
        Navega.Min = 1
        Screen.MousePointer = vbHourglass
        SQL = " SELECT Count(*) FROM CadBanco"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        SQL = " SELECT Codigo FROM CadBanco ORDER BY Codigo"
        Set TblCadBanco = AbreTabela.SqlSELECT(SQL)
        TblCadBanco.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadBanco.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de Bancos"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadBanco.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbExclamation + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadBanco WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadBanco = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadBanco.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção !!!")
            If Msg = vbNo Then
                Proximo.SetFocus
                Exit Sub
            End If
        End If
        Gravar_Tabela
    End If
    OptCodigo_Click
    Proximo.SetFocus
    Exit Sub
End Sub
Private Sub CmdOkEfetivar_Click()
    If TxtCodigo = "" Then Exit Sub
    Botao_Gravar
End Sub
Private Sub Gravar_Click()
    If Opcao = "V" Then
        Limpa_Campos
        GoTo 10
    End If
    Gravar_Tabela
    Limpa_Campos
10
    Gravar.Enabled = False
    TxtCodigo.SetFocus
End Sub
Private Sub Gravar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Primeiro_Click()
    TblCadBanco.MoveFirst
    Ler_Tabela
    Navega.Value = 0
End Sub
Private Sub Primeiro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Anterior_Click()
    On Error Resume Next
    If TblCadBanco.BOF Then Exit Sub
    TblCadBanco.MovePrevious
    If TblCadBanco.BOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao -1
End Sub
Private Sub Anterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Proximo_Click()
    On Error Resume Next
    If TblCadBanco.EOF Then Exit Sub
    TblCadBanco.MoveNext
    If TblCadBanco.EOF Then Exit Sub
    Ler_Tabela
    NavegaPosicao 1
End Sub
Private Sub Proximo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Ultimo_Click()
    On Error Resume Next
    TblCadBanco.MoveLast
    Ler_Tabela
    Navega.Value = Navega.Max
End Sub
Private Sub Ultimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub NavegaPosicao(Optional Valor As Integer = 0)
    If Navega.Value + Valor >= 0 Or Navega.Value + Valor <= Navega.Max Then
        Navega.SelStart = Navega.Value + Valor
    End If
End Sub
Private Sub Navega_Change()
    NavegaPosicao
End Sub
Private Sub Navega_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub Navega_Scroll()
    TblCadBanco.MoveFirst
    TblCadBanco.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadBanco ORDER BY Codigo"
    Set TblCadBanco = AbreTabela.SqlSELECT(SQL)
    TblCadBanco.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub OptNome_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadBanco ORDER BY Nome"
    Set TblCadBanco = AbreTabela.SqlSELECT(SQL)
    TblCadBanco.MoveFirst
    Screen.MousePointer = 0
    Ler_Tabela
    Navega.Value = 0
    Proximo.SetFocus
End Sub
Private Sub OptNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
End Sub
Private Sub TxtCodigo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        Set Foco = Me.TxtCodigo
        FrmGridCadBanco.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If TxtCodigo = "" Then Exit Sub
    MascTip = "###": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If TxtCodigo = "000" Then TxtEmpresa = "01": DescricaoEmpresa
    If TxtCodigo = "100" Then TxtEmpresa = "01": DescricaoEmpresa
    If TxtCodigo = "200" Then TxtEmpresa = "01": DescricaoEmpresa
    If TxtCodigo = "251" Then TxtEmpresa = "01": DescricaoEmpresa
    If TxtCodigo = "900" Then TxtEmpresa = "01": DescricaoEmpresa
    If TxtCodigo = "901" Then TxtEmpresa = "01": DescricaoEmpresa
    If TxtCodigo = "910" Then TxtEmpresa = "01": DescricaoEmpresa
    If TxtCodigo = "999" Then TxtEmpresa = "01": DescricaoEmpresa
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = " SELECT Codigo FROM CadBanco WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadBanco = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadBanco.EOF) Then
        If Opcao = "I" Then
            Ler_Tabela
            MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
            Limpa_Campos
            TxtCodigo.SetFocus
            Exit Sub
        End If
        If Opcao = "V" Then
            Ler_Tabela
            Gravar.Enabled = True
            Gravar.SetFocus
            Exit Sub
        End If
        If Opcao = "A" Or Opcao = "G" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "G" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtBanco_GotFocus()
    TxtBanco.SelStart = 0
    TxtBanco.SelLength = Len(TxtBanco)
    TxtBanco.BackColor = &H80000016
End Sub
Private Sub TxtBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtBanco_LostFocus()
    If TxtBanco <> "" Then
        MascTip = "###/#####": MascCpo = TxtBanco: Mascara: TxtBanco = MascRet
    End If
    TxtBanco.BackColor = &H80000005
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtEmpresa_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtEmpresa.SelStart = 0
    TxtEmpresa.SelLength = Len(TxtEmpresa)
    TxtEmpresa.BackColor = &H80000016
End Sub
Private Sub TxtEmpresa_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtEmpresa = ""
        FocoPoint = True
        Set Foco = Me.TxtEmpresa
        FrmGridCadEmpresa.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEmpresa_LostFocus()
    MensStatusBar ""
    If Len(TxtEmpresa) <> 0 Then
        MascTip = "##": MascCpo = TxtEmpresa: Mascara: TxtEmpresa = MascRet
    End If
    DescricaoEmpresa
    TxtEmpresa.BackColor = &H80000005
End Sub
Private Sub DescricaoEmpresa()
    If TxtCodigo = "000" Then TxtEmpresa = "01"
    If TxtCodigo = "100" Then TxtEmpresa = "01"
    If TxtCodigo = "200" Then TxtEmpresa = "01"
    If TxtCodigo = "251" Then TxtEmpresa = "01"
    If TxtCodigo = "900" Then TxtEmpresa = "01"
    If TxtCodigo = "901" Then TxtEmpresa = "01"
    If TxtCodigo = "910" Then TxtEmpresa = "01"
    If TxtCodigo = "999" Then TxtEmpresa = "01"
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtEmpresa)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblEmpresaDescricao.Caption = Trim(TblCons("Nome"))
    Else
        LblEmpresaDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtEmpresa <> "" Then
                MsgBox "Empresa Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Or Opcao = "G" Then TxtEmpresa = ""
                TxtEmpresa.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtGrupo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtGrupo.SelStart = 0
    TxtGrupo.SelLength = Len(TxtGrupo)
    TxtGrupo.BackColor = &H80000016
End Sub
Private Sub TxtGrupo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtGrupo = ""
        FocoPoint = True
        Set Foco = Me.TxtGrupo
        FrmGridCadBancoGrupo.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGrupo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtGrupo_LostFocus()
    MensStatusBar ""
    If Len(TxtGrupo) <> 0 Then
        MascTip = "##": MascCpo = TxtGrupo: Mascara: TxtGrupo = MascRet
    End If
    DescricaoGrupo
    TxtGrupo.BackColor = &H80000005
End Sub
Private Sub DescricaoGrupo()
    SQL = " SELECT * FROM CadBancoGrupo WHERE Codigo = " + AspTip + TxtGrupo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGrupoDescricao.Caption = Trim(TblCons("Nome"))
    Else
        LblGrupoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtGrupo <> "" Then
                MsgBox "Grupo Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Or Opcao = "G" Then TxtGrupo = ""
                TxtGrupo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtSubGrupo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtSubGrupo.SelStart = 0
    TxtSubGrupo.SelLength = Len(TxtSubGrupo)
    TxtSubGrupo.BackColor = &H80000016
End Sub
Private Sub TxtSubGrupo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtSubGrupo = ""
        FocoPoint = True
        Set Foco = Me.TxtSubGrupo
        FrmGridCadBancoSubGrupo.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtSubGrupo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtSubGrupo_LostFocus()
    MensStatusBar ""
    If Len(TxtSubGrupo) <> 0 Then
        MascTip = "##": MascCpo = TxtSubGrupo: Mascara: TxtSubGrupo = MascRet
    End If
    DescricaoSubGrupo
    TxtSubGrupo.BackColor = &H80000005
End Sub
Private Sub DescricaoSubGrupo()
    SQL = " SELECT * FROM CadBancoSubGrupo WHERE Codigo = " + AspTip + TxtSubGrupo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblSubGrupoDescricao.Caption = Trim(TblCons("Nome"))
    Else
        LblSubGrupoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtSubGrupo <> "" Then
                MsgBox "SubGrupo Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Or Opcao = "G" Then TxtSubGrupo = ""
                TxtSubGrupo.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCep_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCep.SelStart = 0
    TxtCep.SelLength = Len(TxtCep)
    TxtCep.BackColor = &H80000016
End Sub
Private Sub TxtCep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCep = ""
        FocoPoint = True
        Set Foco = Me.TxtCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCep_LostFocus()
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
    End If
    DescricaoCep
    TxtCep.BackColor = &H80000005
End Sub
Private Sub DescricaoCep()
    CepPadrao = TxtCep: VerCepPadrao
    SQL = " SELECT * FROM Cep WHERE Codigo = " + AspTip + TxtCep + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And TxtEndereco = "" Then TxtEndereco = TblCons("Endereco")
    Else
        LblCepDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCep <> "" Then
                MsgBox "CEP Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Or Opcao = "G" Then TxtCep = ""
                TxtCep.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtEndereco_GotFocus()
    TxtEndereco.SelStart = 0
    TxtEndereco.SelLength = Len(TxtEndereco)
    TxtEndereco.BackColor = &H80000016
End Sub
Private Sub TxtEndereco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEndereco_LostFocus()
    TxtEndereco.BackColor = &H80000005
End Sub
Private Sub TxtNumero_GotFocus()
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
End Sub
Private Sub TxtContato_GotFocus()
    TxtContato.SelStart = 0
    TxtContato.SelLength = Len(TxtContato)
    TxtContato.BackColor = &H80000016
End Sub
Private Sub TxtContato_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContato_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtContato_LostFocus()
    TxtContato.BackColor = &H80000005
End Sub
Private Sub TxtFuncao_GotFocus()
    TxtFuncao.SelStart = 0
    TxtFuncao.SelLength = Len(TxtFuncao)
    TxtFuncao.BackColor = &H80000016
End Sub
Private Sub TxtFuncao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtFuncao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFuncao_LostFocus()
    TxtFuncao.BackColor = &H80000005
End Sub
Private Sub TxtConta_GotFocus()
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
End Sub
Private Sub TxtPadraoConta_GotFocus()
    TxtPadraoConta.SelStart = 0
    TxtPadraoConta.SelLength = Len(TxtPadraoConta)
    TxtPadraoConta.BackColor = &H80000016
End Sub
Private Sub TxtPadraoConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtPadraoConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtPadraoConta_LostFocus()
    TxtPadraoConta.BackColor = &H80000005
End Sub
Private Sub TxtContabil_GotFocus()
    If InStr(UCase(CaminhoSistema), UCase("Store")) = 0 Then
        MensStatusBar "[F1]-Grid"
    End If
    TxtContabil.SelStart = 0
    TxtContabil.SelLength = Len(TxtContabil)
    TxtContabil.BackColor = &H80000016
End Sub
Private Sub TxtContabil_KeyDown(KeyCode As Integer, Shift As Integer)
    If InStr(UCase(CaminhoSistema), UCase("Store")) = 0 Then
        If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
            TxtContabil = ""
            FocoPoint = True
            Set Foco = Me.TxtContabil
            FrmGridContPlano.Show
        End If
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContabil_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContabil_LostFocus()
    TxtContabil.BackColor = &H80000005
    If InStr(UCase(CaminhoSistema), UCase("Store")) <> 0 Then Exit Sub
    If TxtContabil <> "" Then
        If Len(TxtContabil) <= 7 Then
            MascTip = "###########-#": MascCpo = TxtContabil: Mascara: TxtContabil = Right(MascRet, 7)
            SQL = " SELECT Classificacao FROM ContPlano WHERE Redutor = " + AspTip + TxtContabil + AspTip
            SQL = SQL + " AND   Empresa = " + MSqlStr("01")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContabil = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "###########-#": MascCpo = TxtContabil: Mascara: TxtContabil = MascRet
        If TxtContabil <> "00000000000-0" Then
            SQL = " SELECT Descricao FROM ContPlano WHERE Classificacao = " + AspTip + TxtContabil + AspTip
            SQL = SQL + " AND   Empresa = " + MSqlStr("01")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                MsgBox Trim(TblCons("Descricao")), vbApplicationModal, "Banco Contabil"
            Else
                MsgBox "Não Cadastrado na Contabilidade", vbExclamation, "Atenção !!!"
                TxtContabil.SetFocus
            End If
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub TxtGarantiaBanco_GotFocus()
    TxtGarantiaBanco.SelStart = 0
    TxtGarantiaBanco.SelLength = Len(TxtGarantiaBanco)
    TxtGarantiaBanco.BackColor = &H80000016
End Sub
Private Sub TxtGarantiaBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGarantiaBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGarantiaBanco_LostFocus()
    TxtGarantiaBanco.BackColor = &H80000005
    If Len(TxtGarantiaBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtGarantiaBanco: Mascara: TxtGarantiaBanco = MascRet
        DescricaoGarantiaBanco
    End If
End Sub
Private Sub DescricaoGarantiaBanco()
    If TxtGarantiaBanco = "" Then Exit Sub
    SQL = " SELECT * FROM CadBanco WHERE Codigo = " + AspTip + TxtGarantiaBanco + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblGarantiaBancoDescricao.Caption = Trim(TblCons("Nome"))
    Else
        LblGarantiaBancoDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtGarantiaBanco <> "" Then
                MsgBox "Banco Garantia Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Or Opcao = "G" Then TxtGarantiaBanco = ""
                TxtGarantiaBanco.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtGarantia_GotFocus()
    TxtGarantia.SelStart = 0
    TxtGarantia.SelLength = Len(TxtGarantia)
    TxtGarantia.BackColor = &H80000016
End Sub
Private Sub TxtGarantia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtGarantia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc(",") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtGarantia_LostFocus()
    TxtGarantia.BackColor = &H80000005
    If Len(TxtGarantia) <> 0 Then
        MascTip = "999999999999#,##": MascCpo = TxtGarantia: Mascara: TxtGarantia = MascRet
    End If
End Sub
