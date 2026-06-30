VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmCadAssociado 
   Caption         =   "Cadastro de Associados"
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
   Icon            =   "FrmCadAssociado.frx":0000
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
      Top             =   420
      Width           =   11355
      Begin VB.TextBox TxtUsuario 
         Height          =   315
         Left            =   1400
         MaxLength       =   30
         TabIndex        =   6
         Top             =   1000
         Width           =   3575
      End
      Begin VB.TextBox TxtBairro 
         Height          =   315
         Left            =   4905
         MaxLength       =   20
         TabIndex        =   18
         Top             =   2400
         Width           =   2415
      End
      Begin VB.TextBox TxtEMail 
         Height          =   315
         Left            =   1400
         MaxLength       =   50
         TabIndex        =   22
         Top             =   2750
         Width           =   5600
      End
      Begin VB.TextBox TxtCodigo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   4
         TabIndex        =   2
         Top             =   300
         Width           =   559
      End
      Begin VB.TextBox TxtNome 
         Height          =   315
         Left            =   1400
         MaxLength       =   30
         TabIndex        =   4
         Top             =   650
         Width           =   3575
      End
      Begin VB.TextBox TxtTipo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   1
         TabIndex        =   8
         Top             =   1350
         Width           =   235
      End
      Begin VB.TextBox TxtCep 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   8
         TabIndex        =   11
         Top             =   1700
         Width           =   1023
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   315
         Left            =   1400
         MaxLength       =   50
         TabIndex        =   14
         Top             =   2050
         Width           =   5800
      End
      Begin VB.TextBox TxtNumero 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7800
         MaxLength       =   6
         TabIndex        =   16
         Top             =   2050
         Width           =   791
      End
      Begin VB.TextBox TxtFone 
         Height          =   315
         Left            =   1400
         MaxLength       =   15
         TabIndex        =   20
         Top             =   2400
         Width           =   2415
      End
      Begin VB.TextBox TxtFavorecido 
         Height          =   315
         Left            =   1400
         MaxLength       =   50
         TabIndex        =   24
         Top             =   3100
         Width           =   5895
      End
      Begin VB.TextBox TxtBanco 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   3
         TabIndex        =   26
         Top             =   3450
         Width           =   705
      End
      Begin VB.TextBox TxtBancoNome 
         Height          =   315
         Left            =   2120
         MaxLength       =   30
         TabIndex        =   27
         Top             =   3450
         Width           =   3575
      End
      Begin VB.TextBox TxtAgencia 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1400
         MaxLength       =   5
         TabIndex        =   29
         Top             =   3800
         Width           =   675
      End
      Begin VB.TextBox TxtCtaCorrente 
         Height          =   315
         Left            =   3860
         MaxLength       =   15
         TabIndex        =   31
         Top             =   3780
         Width           =   1835
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   120
         TabIndex        =   32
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
         TabIndex        =   33
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadAssociado.frx":08CA
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   34
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadAssociado.frx":101C
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   35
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
         TabIndex        =   36
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadAssociado.frx":176E
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   37
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCadAssociado.frx":1EC0
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   38
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCadAssociado.frx":2612
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Código"
         Height          =   195
         Left            =   5535
         TabIndex        =   39
         Top             =   5220
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7320
         TabIndex        =   40
         Top             =   5220
         Width           =   735
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10740
         Top             =   5460
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowAllowDrillDown=   -1  'True
         WindowShowCloseBtn=   -1  'True
         WindowShowProgressCtls=   0   'False
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
         WindowShowRefreshBtn=   -1  'True
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   180
         Top             =   5580
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   10
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":2BAC
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":2EC8
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":31E4
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":3500
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":40F8
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":454C
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":49A0
               Key             =   ""
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":4CBC
               Key             =   ""
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCadAssociado.frx":4FD6
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10590
         TabIndex        =   42
         ToolTipText     =   "EFETIVAR"
         Top             =   4470
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCadAssociado.frx":52F0
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "&Usuário :"
         Height          =   210
         Left            =   300
         TabIndex        =   5
         Top             =   1000
         Width           =   645
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "&Bairro :"
         Height          =   210
         Left            =   4230
         TabIndex        =   17
         Top             =   2400
         Width           =   525
      End
      Begin VB.Label LblEMail 
         AutoSize        =   -1  'True
         Caption         =   "E-Mail :"
         Height          =   210
         Left            =   300
         TabIndex        =   21
         Top             =   2750
         Width           =   510
      End
      Begin VB.Label LblCodigo 
         AutoSize        =   -1  'True
         Caption         =   "&Código :"
         Height          =   210
         Left            =   300
         TabIndex        =   1
         Top             =   300
         Width           =   585
      End
      Begin VB.Label LblNome 
         AutoSize        =   -1  'True
         Caption         =   "&Nome :"
         Height          =   210
         Left            =   300
         TabIndex        =   3
         Top             =   650
         Width           =   495
      End
      Begin VB.Label LblTipo 
         AutoSize        =   -1  'True
         Caption         =   "&Tipo :"
         Height          =   210
         Left            =   300
         TabIndex        =   7
         Top             =   1350
         Width           =   390
      End
      Begin VB.Label LblTipoDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1650
         TabIndex        =   9
         Top             =   1350
         Width           =   5895
      End
      Begin VB.Label LblCep 
         AutoSize        =   -1  'True
         Caption         =   "Ce&p :"
         Height          =   210
         Left            =   300
         TabIndex        =   10
         Top             =   1700
         Width           =   375
      End
      Begin VB.Label LblCepDescricao 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2430
         TabIndex        =   12
         Top             =   1700
         Width           =   6150
      End
      Begin VB.Label LblEndereco 
         AutoSize        =   -1  'True
         Caption         =   "En&dereco :"
         Height          =   210
         Left            =   300
         TabIndex        =   13
         Top             =   2050
         Width           =   780
      End
      Begin VB.Label LblNumero 
         AutoSize        =   -1  'True
         Caption         =   "&Num :"
         Height          =   210
         Left            =   7300
         TabIndex        =   15
         Top             =   2055
         Width           =   405
      End
      Begin VB.Label LblBairro 
         AutoSize        =   -1  'True
         Caption         =   "&Fone :"
         Height          =   210
         Left            =   300
         TabIndex        =   19
         Top             =   2400
         Width           =   450
      End
      Begin VB.Label LblFavorecido 
         AutoSize        =   -1  'True
         Caption         =   "&Favorecido :"
         Height          =   210
         Left            =   300
         TabIndex        =   23
         Top             =   3100
         Width           =   900
      End
      Begin VB.Label LblBanco 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   210
         Left            =   300
         TabIndex        =   25
         Top             =   3450
         Width           =   555
      End
      Begin VB.Label LblAgencia 
         AutoSize        =   -1  'True
         Caption         =   "Agencia :"
         Height          =   210
         Left            =   270
         TabIndex        =   28
         Top             =   3800
         Width           =   690
      End
      Begin VB.Label LblCtaCorrente 
         AutoSize        =   -1  'True
         Caption         =   "Cta.Corrente :"
         Height          =   210
         Left            =   2790
         TabIndex        =   30
         Top             =   3810
         Width           =   1005
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   41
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
         NumButtons      =   13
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
            Key             =   "CmdTipo"
            Object.ToolTipText     =   "Tipos de Associados"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCadAssociado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A As Integer
Dim Codigo As String
Dim Opcao As String
Dim TblCadAssociado As Recordset
Dim TblCadAssociadoAux As Recordset

Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Ativa_Botao
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de CadAssociados"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de CadAssociados"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
    TlbOpcoes.Buttons(1).Enabled = True
    TlbOpcoes.Buttons(2).Enabled = True
    TlbOpcoes.Buttons(3).Enabled = True
    TlbOpcoes.Buttons(4).Enabled = True
    TlbOpcoes.Buttons(5).Enabled = True
    TlbOpcoes.Buttons(6).Enabled = True
    TlbOpcoes.Buttons(7).Enabled = True
    TlbOpcoes.Buttons(9).Enabled = True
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
    Limpa_Campos
    Desativa_Campos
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
    Ativa_Campos
End Sub
Private Sub Ativa_Campos()
    TxtCodigo.Enabled = True
    TxtNome.Enabled = True
    TxtUsuario.Enabled = True
    TxtTipo.Enabled = True
    TxtCep.Enabled = True
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtBairro.Enabled = True
    TxtFone.Enabled = True
    TxtFavorecido.Enabled = True
    TxtEMail.Enabled = True
    TxtBanco.Enabled = True
    TxtBancoNome.Enabled = True
    TxtAgencia.Enabled = True
    TxtCtaCorrente.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtUsuario.Enabled = False
    TxtTipo.Enabled = False
    TxtCep.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtBairro.Enabled = False
    TxtFone.Enabled = False
    TxtFavorecido.Enabled = False
    TxtEMail.Enabled = False
    TxtBanco.Enabled = False
    TxtBancoNome.Enabled = False
    TxtAgencia.Enabled = False
    TxtCtaCorrente.Enabled = False
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    SQL = " SELECT * FROM CadAssociado WHERE Codigo = " + AspTip + TblCadAssociado("Codigo") + AspTip
    Set TblCadAssociadoAux = AbreTabela.SqlSELECT(SQL)
    If Not (IsNull(TblCadAssociadoAux("Codigo"))) Then TxtCodigo = TblCadAssociadoAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadAssociadoAux("Nome"))) Then TxtNome = TblCadAssociadoAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadAssociadoAux("Usuario"))) Then TxtUsuario = TblCadAssociadoAux("Usuario") Else TxtUsuario = ""
    If Not (IsNull(TblCadAssociadoAux("Tipo"))) Then TxtTipo = TblCadAssociadoAux("Tipo") Else TxtTipo = ""
    If Not (IsNull(TblCadAssociadoAux("Cep"))) Then TxtCep = TblCadAssociadoAux("Cep") Else TxtCep = ""
    If Not (IsNull(TblCadAssociadoAux("Endereco"))) Then TxtEndereco = TblCadAssociadoAux("Endereco") Else TxtEndereco = ""
    If Not (IsNull(TblCadAssociadoAux("Numero"))) Then TxtNumero = TblCadAssociadoAux("Numero") Else TxtNumero = ""
    If Not (IsNull(TblCadAssociadoAux("Bairro"))) Then TxtBairro = TblCadAssociadoAux("Bairro") Else TxtBairro = ""
    If Not (IsNull(TblCadAssociadoAux("Fone"))) Then TxtFone = TblCadAssociadoAux("Fone") Else TxtFone = ""
    If Not (IsNull(TblCadAssociadoAux("Favorecido"))) Then TxtFavorecido = TblCadAssociadoAux("Favorecido") Else TxtFavorecido = ""
    If Not (IsNull(TblCadAssociadoAux("EMail"))) Then TxtEMail = TblCadAssociadoAux("EMail") Else TxtEMail = ""
    If Not (IsNull(TblCadAssociadoAux("Banco"))) Then TxtBanco = TblCadAssociadoAux("Banco") Else TxtBanco = ""
    If Not (IsNull(TblCadAssociadoAux("Banconome"))) Then TxtBancoNome = TblCadAssociadoAux("Banconome") Else TxtBancoNome = ""
    If Not (IsNull(TblCadAssociadoAux("Agencia"))) Then TxtAgencia = TblCadAssociadoAux("Agencia") Else TxtAgencia = ""
    If Not (IsNull(TblCadAssociadoAux("Ctacorrente"))) Then TxtCtaCorrente = TblCadAssociadoAux("Ctacorrente") Else TxtCtaCorrente = ""
    DescricaoTipo
    DescricaoCep
    DescricaoBanco
    Codigo = TxtCodigo
End Sub
Private Sub Gravar_Tabela()
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoOk As Boolean
    Dim CpoTmp(99) As String
    Dim CpoTxt(99) As TextBox
    NCpo = 0
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Codigo": Set CpoTxt(NCpo) = TxtCodigo: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Nome": Set CpoTxt(NCpo) = TxtNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Usuario": Set CpoTxt(NCpo) = TxtUsuario: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Tipo": Set CpoTxt(NCpo) = TxtTipo: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Cep": Set CpoTxt(NCpo) = TxtCep: CpoMas(NCpo) = "########"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Endereco": Set CpoTxt(NCpo) = TxtEndereco: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Numero": Set CpoTxt(NCpo) = TxtNumero: CpoMas(NCpo) = "A6"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Bairro": Set CpoTxt(NCpo) = TxtBairro: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Fone": Set CpoTxt(NCpo) = TxtFone: CpoMas(NCpo) = "A15"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Favorecido": Set CpoTxt(NCpo) = TxtFavorecido: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "EMail": Set CpoTxt(NCpo) = TxtEMail: CpoMas(NCpo) = "A50"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Banco": Set CpoTxt(NCpo) = TxtBanco: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Banconome": Set CpoTxt(NCpo) = TxtBancoNome: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Agencia": Set CpoTxt(NCpo) = TxtAgencia: CpoMas(NCpo) = "#####"
    NCpo = NCpo + 1: CpoTmp(NCpo) = "Ctacorrente": Set CpoTxt(NCpo) = TxtCtaCorrente: CpoMas(NCpo) = "A15"
    If Opcao = "E" Then
        Screen.MousePointer = vbHourglass
        SQL = " DELETE FROM CadAssociado WHERE Codigo = " + MSqlStr(TxtCodigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao = "I" Then
        Screen.MousePointer = vbHourglass
       '********************************************************************
       SQL = " INSERT INTO CadAssociado(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + CpoTmp(A)
            End If
        Next A
        SQL = SQL + " , " + Chr(13)
        SQL = SQL + "UltimaAlteracao"
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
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
        SQL = SQL + " , " + Chr(13)
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
        Exit Sub
    End If
    If Opcao <> "I" Then
        Screen.MousePointer = vbHourglass
        SQL = "UPDATE CadAssociado SET " + Chr(13)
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
        SQL = SQL + " , " + Chr(13)
        SQL = SQL + "UltimaAlteracao = "
        MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CStr(Date): Mascara
        SQL = SQL + MascRetSql
        SQL = SQL + Chr(13) + "WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
        Screen.MousePointer = 0
    End If
End Sub
Private Sub Limpa_Campos()
    TxtCodigo = ""
    TxtNome = ""
    TxtUsuario = ""
    TxtTipo = ""
    TxtCep = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtBairro = ""
    TxtFone = ""
    TxtFavorecido = ""
    TxtEMail = ""
    TxtBanco = ""
    TxtBancoNome = ""
    TxtAgencia = ""
    TxtCtaCorrente = ""
    LblCepDescricao.Caption = ""
    LblTipoDescricao.Caption = ""
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
   Dim Controle As Control
   SQL = " SELECT " + Chr(13)
   SQL = SQL + " COLUMN_NAME  AS Coluna ,NULLABLE  AS Nulo " + Chr(13)
   SQL = SQL + " FROM " + Chr(13)
   SQL = SQL + " ALL_TAB_COLUMNS " + Chr(13)
   SQL = SQL + " WHERE " + Chr(13)
   SQL = SQL + "  TABLE_NAME = " + AspTip + UCase("CadAssociado") + AspTip + Chr(13)
   SQL = SQL + " AND " + Chr(13)
   SQL = SQL + " OWNER =" + MSqlStr(UCase(CaminhoOracle))
   SQL = SQL + " AND " + Chr(13)
   SQL = SQL + " NULLABLE = " + MSqlStr("N") + Chr(13)
   Set TblCons = AbreTabela.SqlSELECT(SQL)
   If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
           For Each Controle In Me
               If TypeOf Controle Is TextBox Then
                   If UCase(Controle.Name) = UCase("Txt" + TblCons("Coluna")) Then
                       If Controle = "" Then Controle.SetFocus: Set TblCons = Nothing: Exit Sub
                   End If
               End If
           Next
           TblCons.MoveNext
       Wend
   End If
   Set TblCons = Nothing
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
   'If TxtUsuario = "" Then TxtUsuario.SetFocus: Exit Sub
    If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
    If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
   'If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
   'If TxtBairro = "" Then TxtBairro.SetFocus: Exit Sub
   'If TxtFone = "" Then TxtFone.SetFocus: Exit Sub
   'If TxtFavorecido = "" Then TxtFavorecido.SetFocus: Exit Sub
   'If TxtEMail = "" Then TxtEMail.SetFocus: Exit Sub
   'If TxtBanco = "" Then TxtBanco.SetFocus: Exit Sub
   'If TxtBancoNome = "" Then TxtBancoNome.SetFocus: Exit Sub
   'If TxtAgencia = "" Then TxtAgencia.SetFocus: Exit Sub
   'If TxtCtaCorrente = "" Then TxtCtaCorrente.SetFocus: Exit Sub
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
        SQL = " SELECT Count(*) FROM CadAssociado"
        Set TblCadAssociado = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCadAssociado(0)
        Set TblCadAssociado = Nothing
        SQL = " SELECT Codigo FROM CadAssociado ORDER BY Codigo"
        Set TblCadAssociado = AbreTabela.SqlSELECT(SQL)
        TblCadAssociado.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        FrmRelCadAssociado.Show
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadAssociado.Show
    End If
    If Button.Key = "CmdTipo" Then
        FrmCadAssociadoTipo.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
    If Button.Key = "CmdSobre" Then
        Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
        
        FileCopy Arq, "C:\Linner\Video"
        FrmReadMe.Show
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadAssociado WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadAssociado = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadAssociado.EOF) Then
                MsgBox "Já Cadastrado", vbExclamation, "Atenção !!!"
                TxtCodigo.SetFocus
                Exit Sub
            End If
            Msg = MsgBox("Será feita a alteração em uma CHAVE PRIMÁRIA que" + Chr(13) + "PODERÁ INTERFERIR nos RELACIONAMENTOS do Sistema ..." + Chr(13) + Chr(13) + "Deseja validar mesmo assim  ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção !!!")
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
    TblCadAssociado.MoveFirst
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
    If TblCadAssociado.BOF Then Exit Sub
    TblCadAssociado.MovePrevious
    If TblCadAssociado.BOF Then Exit Sub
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
    If TblCadAssociado.EOF Then Exit Sub
    TblCadAssociado.MoveNext
    If TblCadAssociado.EOF Then Exit Sub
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
    TblCadAssociado.MoveLast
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
    On Error Resume Next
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
    TblCadAssociado.MoveFirst
    TblCadAssociado.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadAssociado ORDER BY Codigo"
    Set TblCadAssociado = AbreTabela.SqlSELECT(SQL)
    TblCadAssociado.MoveFirst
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
    SQL = " SELECT Codigo FROM CadAssociado ORDER BY Nome"
    Set TblCadAssociado = AbreTabela.SqlSELECT(SQL)
    TblCadAssociado.MoveFirst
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
    If Opcao = "" Then Exit Sub
    If Opcao = "I" Then
        TxtCodigo = PSqlRegSeq("CadAssociado")
        TxtCodigo.Locked = True
    Else
        TxtCodigo.Locked = False
        FGrid = False
    End If
    Set TblCadAssociado = Nothing
    MensStatusBar "[F1]-Grid"
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
    TxtCodigo.BackColor = &H80000016
End Sub
Private Sub TxtCodigo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCodigo = ""
        FocoPoint = True
        FGrid = True
        Set Foco = Me.TxtCodigo
        FrmGridCadAssociado.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    If TxtCodigo = "" Then Exit Sub
    MascTip = "####": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    SQL = " SELECT Codigo FROM CadAssociado WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadAssociado = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadAssociado.EOF) Then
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
        If Opcao = "A" Then Ler_Tabela: Exit Sub
        If Opcao = "E" Then Ler_Tabela: Gravar.Enabled = True: Gravar.SetFocus: Exit Sub
        If Opcao = "C" Then Ler_Tabela: Proximo.SetFocus: Exit Sub
    Else
        If Opcao = "A" Or Opcao = "E" Or Opcao = "V" Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtCodigo.SetFocus
            Exit Sub
        End If
    End If
End Sub
Private Sub TxtNome_GotFocus()
    TxtNome.SelStart = 0
    TxtNome.SelLength = Len(TxtNome)
    TxtNome.BackColor = &H80000016
End Sub
Private Sub TxtNome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
End Sub
Private Sub TxtUsuario_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtUsuario.SelStart = 0
    TxtUsuario.SelLength = Len(TxtUsuario)
    TxtUsuario.BackColor = &H80000016
End Sub
Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtUsuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtUsuario = ""
        FocoPoint = True
        Set Foco = Me.TxtUsuario
        FrmGridMnuUsuario.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuario_LostFocus()
    MensStatusBar ""
    TxtUsuario.BackColor = &H80000005
    If TxtUsuario <> "" Then
        SQL = " SELECT Usuario FROM MnuUsuario WHERE Usuario = " + AspTip + TxtUsuario + AspTip + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then
           MsgBox "Usuario Não Cadastrado", vbExclamation, "Atenção !!!"
           TxtUsuario.SetFocus
        End If
    End If
End Sub
Private Sub TxtTipo_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipo = ""
        FocoPoint = True
        Set Foco = FrmCadAssociado.TxtTipo
        FrmGridCadAssociadoTipo.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipo) <> 0 Then
        DescricaoTipo
    End If
End Sub
Private Sub DescricaoTipo()
    On Error Resume Next
    SQL = " SELECT * FROM CadAssociadoTipo WHERE Codigo = " + AspTip + TxtTipo + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTipoDescricao.Caption = Trim(TblCons("Nome"))
    Else
        LblTipoDescricao.Caption = ""
        If TxtTipo <> "" Then
            MsgBox "Tipo Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtTipo.SetFocus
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
        Set Foco = FrmCadAssociado.TxtCep
        FrmGridCepPadrao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCep_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCep_LostFocus()
    TxtCep.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
        DescricaoCep
    End If
End Sub
Private Sub DescricaoCep()
    CepPadrao = TxtCep: VerCepPadrao
    On Error Resume Next
    SQL = " SELECT * FROM Cep WHERE Codigo = " + AspTip + TxtCep + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If Not IsNull(TblCons("Endereco")) And TxtEndereco = "" Then TxtEndereco = TblCons("Endereco")
        If Not IsNull(TblCons("Bairro")) And TxtBairro = "" Then TxtBairro = TblCons("Bairro")
    Else
        LblCepDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCep <> "" Then
                MsgBox "CEP Não Cadastrado", vbExclamation, "Atenção !!!"
                If Opcao = "A" Then TxtCep = ""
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEndereco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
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
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
End Sub
Private Sub TxtBairro_GotFocus()
    TxtBairro.SelStart = 0
    TxtBairro.SelLength = Len(TxtBairro)
    TxtBairro.BackColor = &H80000016
End Sub
Private Sub TxtBairro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBairro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtFone_GotFocus()
    TxtFone.SelStart = 0
    TxtFone.SelLength = Len(TxtFone)
    TxtFone.BackColor = &H80000016
End Sub
Private Sub TxtFone_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFone_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtFone_LostFocus()
    TxtFone.BackColor = &H80000005
End Sub
Private Sub TxtEmail_GotFocus()
    TxtEMail.SelStart = 0
    TxtEMail.SelLength = Len(TxtEMail)
    TxtEMail.BackColor = &H80000016
End Sub
Private Sub TxtEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmail_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(LCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtEmail_LostFocus()
    TxtEMail.BackColor = &H80000005
End Sub
Private Sub TxtFavorecido_GotFocus()
    TxtFavorecido.SelStart = 0
    TxtFavorecido.SelLength = Len(TxtFavorecido)
    TxtFavorecido.BackColor = &H80000016
End Sub
Private Sub TxtFavorecido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFavorecido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtFavorecido_LostFocus()
    TxtFavorecido.BackColor = &H80000005
End Sub
Private Sub TxtBanco_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtBanco.SelStart = 0
    TxtBanco.SelLength = Len(TxtBanco)
    TxtBanco.BackColor = &H80000016
End Sub
Private Sub TxtBanco_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtBanco = ""
        FocoPoint = True
        Set Foco = FrmCadAssociado.TxtBanco
        FrmGridCobBanco.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtBanco_LostFocus()
    TxtBanco.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtBanco) <> 0 Then
        MascTip = "###": MascCpo = TxtBanco: Mascara: TxtBanco = MascRet
        DescricaoBanco
    End If
End Sub
Private Sub DescricaoBanco()
    On Error Resume Next
    SQL = " SELECT * FROM CobBanco WHERE Codigo = " + AspTip + TxtBanco + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TxtBancoNome = TblCons("Nome")
    Else
        If TxtBanco <> "" Then
            MsgBox "Banco Não Cadastrado", vbExclamation, "Atenção !!!"
            TxtBanco.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtBanconome_GotFocus()
    TxtBancoNome.SelStart = 0
    TxtBancoNome.SelLength = Len(TxtBancoNome)
    TxtBancoNome.BackColor = &H80000016
End Sub
Private Sub TxtBanconome_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtBanconome_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtBanconome_LostFocus()
    TxtBancoNome.BackColor = &H80000005
End Sub
Private Sub TxtAgencia_GotFocus()
    TxtAgencia.SelStart = 0
    TxtAgencia.SelLength = Len(TxtAgencia)
    TxtAgencia.BackColor = &H80000016
End Sub
Private Sub TxtAgencia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAgencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAgencia_LostFocus()
    TxtAgencia.BackColor = &H80000005
    If Len(TxtAgencia) <> 0 Then
        MascTip = "#####": MascCpo = TxtAgencia: Mascara: TxtAgencia = MascRet
    End If
End Sub
Private Sub TxtCtacorrente_GotFocus()
    TxtCtaCorrente.SelStart = 0
    TxtCtaCorrente.SelLength = Len(TxtCtaCorrente)
    TxtCtaCorrente.BackColor = &H80000016
End Sub
Private Sub TxtCtacorrente_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCtacorrente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar: Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtCtacorrente_LostFocus()
    TxtCtaCorrente.BackColor = &H80000005
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    If CaminhoCliente = "CAP" Then SeverOk = "": Exit Sub
    If ServicoOracle = "MATRIZ" Then Exit Sub
End Sub
Private Sub Exportar()
    SQL = " SELECT Count(CadAssociado.Codigo) AS Linhas FROM CadAssociado WHERE CadAssociado.UltimaAlteracao IS NOT  NULL "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Regs = TblCons("Linhas")
    Set TblCons = Nothing
    If Regs <> 0 Then
        If Regs = 1 Then
            Ms$ = Ms$ + "EXISTE " + CStr(Regs) + " REGISTRO ALTERADO NESTE SISTEMA" + Chr(13)
        Else
            Ms$ = Ms$ + "EXISTEM " + CStr(Regs) + " REGISTROS ALTERADOS NESTE SISTEMA" + Chr(13)
        End If
        Ms$ = Ms$ + "DESEJA VALIDAR O SISTEMA INTEGRADO ???"
        Msg = MsgBox(Ms$, vbQuestion + vbYesNo, "Atenção !!!")
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = " SELECT * FROM CadAssociado WHERE CadAssociado.UltimaAlteracao IS NOT  NULL "
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Open "F:\Integrado\" + CaminhoOracle + "\Tmp\Associad.Txt" For Append As #1
            TblCons.MoveFirst
100
            Print #1, "Codigo"; Tab(20); TblCons("Codigo")
            Print #1, "Nome"; Tab(20); TblCons("Nome")
            Print #1, "Tipo"; Tab(20); TblCons("Tipo")
            Print #1, "Cep"; Tab(20); TblCons("Cep")
            Print #1, "Endereco"; Tab(20); TblCons("Endereco")
            Print #1, "Numero"; Tab(20); TblCons("Numero")
            Print #1, "Bairro"; Tab(20); TblCons("Bairro")
            SQL = " SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
            Set TblConsCep = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCep.EOF) Then
                Print #1, "Cidade"; Tab(20); TblConsCep("Nome")
                Print #1, "Uf"; Tab(20); TblConsCep("Uf")
            Else
                Print #1, "Cidade"; Tab(20); "Null"
                Print #1, "Uf"; Tab(20); "Null"
            End If
            Set TblConsCep = Nothing
            Print #1, "Favorecido"; Tab(20); TblCons("Favorecido")
            Print #1, "Banco"; Tab(20); TblCons("Banco")
            Print #1, "BancoNome"; Tab(20); TblCons("BancoNome")
            Print #1, "Agencia"; Tab(20); TblCons("Agencia")
            Print #1, "CtaCorrente"; Tab(20); TblCons("CtaCorrente")
            Print #1, String$(80, "-")
            If TblCons.EOF Then GoTo 200
            TblCons.MoveNext
            If TblCons.EOF Then GoTo 200
            GoTo 100
200
            Set TblCons = Nothing
            Close 1
            SQL = "UPDATE CadAssociado SET "
            SQL = SQL + "UltimaAlteracao = NULL"
            AbreTabela.SqlSELECT (SQL)
            Screen.MousePointer = 0
        End If
    End If
End Sub
