VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmCafCadEmpresa 
   Caption         =   "Cadastro de Empresas-Dados Complementares"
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
   Icon            =   "FrmCafCadEmpresa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5895
      Left            =   30
      TabIndex        =   0
      Top             =   390
      Width           =   11415
      Begin Crystal.CrystalReport Imprimir 
         Left            =   0
         Top             =   5370
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Frame FraVinculo 
         Height          =   800
         Left            =   120
         TabIndex        =   42
         Top             =   4950
         Width           =   11145
         Begin VB.CommandButton CmdCancel 
            Caption         =   "&Cancelar"
            Height          =   550
            Left            =   210
            Picture         =   "FrmCafCadEmpresa.frx":030A
            Style           =   1  'Graphical
            TabIndex        =   43
            Top             =   150
            Width           =   10800
         End
      End
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   4695
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   11145
         _ExtentX        =   19659
         _ExtentY        =   8281
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Cadastro"
         TabPicture(0)   =   "FrmCafCadEmpresa.frx":0894
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraCadastroPrincipal"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Dados"
         TabPicture(1)   =   "FrmCafCadEmpresa.frx":08B0
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FraGrupoPrincipal"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame FraGrupoPrincipal 
            Height          =   4035
            Left            =   -74730
            TabIndex        =   35
            Top             =   510
            Width           =   10515
            Begin VB.TextBox TxtInclusaoManual 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5000
               MaxLength       =   1
               TabIndex        =   41
               ToolTipText     =   "Permite recuperação de créditos de meses anteriores e este seja aplicado na geração do bloco g126  "
               Top             =   1100
               Width           =   270
            End
            Begin VB.TextBox TxtRecuperaIcmsMesAnterior 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5000
               MaxLength       =   1
               TabIndex        =   39
               ToolTipText     =   "Permite recuperação de créditos de meses anteriores e este seja aplicado na geração do bloco g126  "
               Top             =   750
               Width           =   270
            End
            Begin VB.TextBox TxtIcmsFormacaoFinalizado 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   5000
               MaxLength       =   1
               TabIndex        =   37
               ToolTipText     =   "Vai se creditar do valor ICMS de bens em formação ou somente após finalizado  "
               Top             =   390
               Width           =   270
            End
            Begin VB.Label LblInclusaoManual 
               AutoSize        =   -1  'True
               Caption         =   "Permite Inclusão de Bens Manuamente ou Somente pela Gems :"
               Height          =   210
               Left            =   400
               TabIndex        =   40
               Top             =   1100
               Width           =   4575
            End
            Begin VB.Label LblCatConformidade 
               AutoSize        =   -1  'True
               Caption         =   "Permite recuperação de créditos de meses anteriores   :"
               Height          =   210
               Left            =   400
               TabIndex        =   38
               Top             =   750
               Width           =   4065
            End
            Begin VB.Label LblCatEntrPrazo 
               AutoSize        =   -1  'True
               Caption         =   "Creditar o valor ICMS de bens em formação :  "
               Height          =   210
               Left            =   400
               TabIndex        =   36
               Top             =   390
               Width           =   3315
            End
         End
         Begin VB.Frame FraCadastroPrincipal 
            Height          =   3975
            Left            =   150
            TabIndex        =   2
            Top             =   450
            Width           =   10875
            Begin VB.TextBox TxtIMunicipal 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   5820
               Locked          =   -1  'True
               MaxLength       =   12
               TabIndex        =   32
               Top             =   2910
               Width           =   2183
            End
            Begin VB.TextBox TxtCnae 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   7
               TabIndex        =   30
               Top             =   2910
               Width           =   1320
            End
            Begin VB.TextBox TxtComplemento 
               CausesValidation=   0   'False
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   100
               TabIndex        =   14
               Top             =   1440
               Width           =   6915
            End
            Begin VB.TextBox TxtIE 
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   18
               TabIndex        =   26
               Top             =   2640
               Width           =   2183
            End
            Begin VB.TextBox TxtCnpj 
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   18
               TabIndex        =   24
               Top             =   2340
               Width           =   2183
            End
            Begin VB.TextBox TxtFantasia 
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   15
               TabIndex        =   18
               Top             =   2040
               Width           =   2000
            End
            Begin VB.TextBox TxtNome 
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   40
               TabIndex        =   6
               Top             =   540
               Width           =   4735
            End
            Begin VB.TextBox TxtCodigo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2100
               MaxLength       =   2
               TabIndex        =   4
               Top             =   240
               Width           =   400
            End
            Begin VB.TextBox TxtCep 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   8
               TabIndex        =   8
               Top             =   840
               Width           =   1023
            End
            Begin VB.TextBox TxtEndereco 
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   11
               Top             =   1140
               Width           =   5895
            End
            Begin VB.TextBox TxtNumero 
               Height          =   285
               Left            =   7995
               Locked          =   -1  'True
               MaxLength       =   6
               TabIndex        =   12
               Top             =   1140
               Width           =   1020
            End
            Begin VB.TextBox TxtFone 
               Height          =   285
               Left            =   7020
               Locked          =   -1  'True
               MaxLength       =   15
               TabIndex        =   20
               Top             =   1740
               Width           =   2000
            End
            Begin VB.TextBox TxtTipo 
               Alignment       =   2  'Center
               Height          =   285
               Left            =   8700
               Locked          =   -1  'True
               MaxLength       =   18
               TabIndex        =   28
               Top             =   2640
               Width           =   300
            End
            Begin VB.TextBox TxtBairro 
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   15
               TabIndex        =   16
               Top             =   1740
               Width           =   3915
            End
            Begin VB.TextBox TxtFax 
               Height          =   285
               Left            =   7020
               Locked          =   -1  'True
               MaxLength       =   15
               TabIndex        =   22
               Top             =   2040
               Width           =   2000
            End
            Begin VB.TextBox TxtEmail 
               CausesValidation=   0   'False
               Height          =   285
               Left            =   2100
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   34
               Top             =   3210
               Width           =   5895
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "Inscr.Municipal :"
               Height          =   210
               Left            =   4620
               TabIndex        =   31
               Top             =   2910
               Width           =   1155
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "CNAE :"
               Height          =   210
               Left            =   930
               TabIndex        =   29
               Top             =   2910
               Width           =   510
            End
            Begin VB.Label LblComplemento 
               AutoSize        =   -1  'True
               Caption         =   "&Complemento :"
               Height          =   210
               Left            =   930
               TabIndex        =   13
               Top             =   1440
               Width           =   1050
            End
            Begin VB.Label LblIE 
               AutoSize        =   -1  'True
               Caption         =   "Inscr.Estadual :"
               Height          =   210
               Left            =   930
               TabIndex        =   25
               Top             =   2640
               Width           =   1110
            End
            Begin VB.Label LblEmail 
               AutoSize        =   -1  'True
               Caption         =   "E&mail :"
               Height          =   210
               Left            =   930
               TabIndex        =   33
               Top             =   3210
               Width           =   450
            End
            Begin VB.Label LblCnpj 
               AutoSize        =   -1  'True
               Caption         =   "Cnp&j :"
               Height          =   210
               Left            =   930
               TabIndex        =   23
               Top             =   2340
               Width           =   405
            End
            Begin VB.Label LblFantasia 
               AutoSize        =   -1  'True
               Caption         =   "&Fantasia :"
               Height          =   210
               Index           =   0
               Left            =   930
               TabIndex        =   17
               Top             =   2040
               Width           =   705
            End
            Begin VB.Label LblNome 
               AutoSize        =   -1  'True
               Caption         =   "&Nome :"
               Height          =   210
               Left            =   930
               TabIndex        =   5
               Top             =   540
               Width           =   495
            End
            Begin VB.Label LblCodigo 
               AutoSize        =   -1  'True
               Caption         =   "C&odigo :"
               Height          =   210
               Left            =   930
               TabIndex        =   3
               Top             =   240
               Width           =   585
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               Caption         =   "Ce&p :"
               Height          =   210
               Left            =   930
               TabIndex        =   7
               Top             =   840
               Width           =   375
            End
            Begin VB.Label LblCepDescricao 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3105
               TabIndex        =   9
               Top             =   840
               Width           =   5895
            End
            Begin VB.Label LblEndereço 
               AutoSize        =   -1  'True
               Caption         =   "En&dereço :"
               Height          =   210
               Left            =   930
               TabIndex        =   10
               Top             =   1140
               Width           =   780
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "&Fone : "
               Height          =   210
               Left            =   6510
               TabIndex        =   19
               Top             =   1740
               Width           =   495
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "(C)omércio  /  (I)ndústria  /  (V)arejo  (T)ransformação :"
               ForeColor       =   &H000000FF&
               Height          =   210
               Left            =   4605
               TabIndex        =   27
               Top             =   2640
               Width           =   3990
            End
            Begin VB.Label LblFantasia 
               AutoSize        =   -1  'True
               Caption         =   "&Bairro :"
               Height          =   210
               Index           =   1
               Left            =   930
               TabIndex        =   15
               Top             =   1740
               Width           =   525
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "&Fax : "
               Height          =   210
               Left            =   6480
               TabIndex        =   21
               Top             =   2040
               Width           =   405
            End
         End
      End
      Begin Threed.SSCommand Gravar 
         Height          =   495
         Left            =   150
         TabIndex        =   44
         Top             =   5100
         Width           =   10515
         _Version        =   65536
         _ExtentX        =   18547
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&Gravar"
         BevelWidth      =   5
      End
      Begin Threed.SSCommand Primeiro 
         Height          =   360
         Left            =   240
         TabIndex        =   45
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafCadEmpresa.frx":08CC
      End
      Begin Threed.SSCommand Anterior 
         Height          =   360
         Left            =   600
         TabIndex        =   46
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafCadEmpresa.frx":101E
      End
      Begin MSComctlLib.Slider Navega 
         Height          =   390
         Left            =   960
         TabIndex        =   47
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
         TabIndex        =   48
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafCadEmpresa.frx":1770
      End
      Begin Threed.SSCommand Ultimo 
         Height          =   360
         Left            =   4380
         TabIndex        =   49
         Top             =   5160
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   635
         _StockProps     =   78
         AutoSize        =   2
         Picture         =   "FrmCafCadEmpresa.frx":1EC2
      End
      Begin Threed.SSCommand CmdAtualizar 
         Height          =   360
         Left            =   4740
         TabIndex        =   50
         Top             =   5160
         Visible         =   0   'False
         Width           =   360
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   1482
         _StockProps     =   78
         Picture         =   "FrmCafCadEmpresa.frx":2614
      End
      Begin VB.OptionButton OptCodigo 
         Caption         =   "Codigo"
         Height          =   195
         Left            =   5535
         TabIndex        =   51
         Top             =   5220
         Value           =   -1  'True
         Width           =   1000
      End
      Begin VB.OptionButton OptNome 
         Caption         =   "Nome"
         Height          =   195
         Left            =   7360
         TabIndex        =   52
         Top             =   5220
         Width           =   1000
      End
      Begin Threed.SSCommand CmdOkEfetivar 
         Height          =   540
         Left            =   10710
         TabIndex        =   53
         ToolTipText     =   "EFETIVAR"
         Top             =   5100
         Width           =   540
         _Version        =   65536
         _ExtentX        =   953
         _ExtentY        =   953
         _StockProps     =   78
         AutoSize        =   1
         Picture         =   "FrmCafCadEmpresa.frx":2BAE
      End
      Begin MSComctlLib.ImageList ImlOpcoes 
         Left            =   450
         Top             =   5460
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   8
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafCadEmpresa.frx":3488
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafCadEmpresa.frx":37A4
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafCadEmpresa.frx":3AC0
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafCadEmpresa.frx":3DDC
               Key             =   ""
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafCadEmpresa.frx":46B8
               Key             =   ""
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafCadEmpresa.frx":49D4
               Key             =   ""
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafCadEmpresa.frx":4E28
               Key             =   ""
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmCafCadEmpresa.frx":527C
               Key             =   ""
            EndProperty
         EndProperty
      End
   End
   Begin MSComctlLib.Toolbar TlbOpcoes 
      Align           =   1  'Align Top
      Height          =   360
      Left            =   0
      TabIndex        =   54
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
            Object.Visible         =   0   'False
            Key             =   "CmdIncluir"
            Object.ToolTipText     =   "Incluir"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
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
            Object.Visible         =   0   'False
            Key             =   "CmdListar"
            Object.ToolTipText     =   "Listar"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSair"
            Object.ToolTipText     =   "Sair"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "CmdSobre"
            Object.ToolTipText     =   "Informações Operacionais"
            ImageIndex      =   9
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "FrmCafCadEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim TblCadEmpresa As Recordset
Dim TblCadEmpresaAux As Recordset
Dim TblCafCadEmpresa As Recordset
Dim TblCafCadEmpresaAux As Recordset
Dim Codigo As String
Dim EmpCarrega As Boolean
Dim EmpBase    As String
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    Ativa_Botao
    SQL = "SELECT Codigo FROM CadEmpresa WHERE Codigo NOT IN (SELECT Codigo FROM CafCadEmpresa)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            SQL = " INSERT INTO CafCadEmpresa (Codigo) VALUES (" + MSqlStr(TblCons("Codigo")) + ")"
            AbreTabela.SqlSELECT (SQL)
            TblCons.MoveNext
       Wend
    End If
    Set TblCons = Nothing
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Empresas"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MDIForm1.StatusBar1.Panels(2).Picture = Me.Icon
    MDIForm1.StatusBar1.Panels(1) = "Cadastro de Empresas"
    MDIForm1.StatusBar1.Panels(1).Picture = MDIForm1.Image1.Picture
End Sub
Private Sub Ativa_Botao()
    Desativa_Campos
    '****************************************************************************************************************************
    Dim Botoes As String
    Dim Forms As String
    Botoes = "07"
    Forms = UCase("CadEmpresa")
    Dim Botao(20) As String
    Dim PosBotao(20) As Integer
    Botao(1) = "Inclusão":               PosBotao(1) = 1
    Botao(2) = "Exclusão":               PosBotao(2) = 2
    Botao(3) = "Alteração":              PosBotao(3) = 3
    Botao(4) = "Verificar":              PosBotao(4) = 4
    Botao(5) = "Consultar":              PosBotao(5) = 5
    Botao(6) = "Grid de Consulta":       PosBotao(6) = 6
    Botao(7) = "Listagens":              PosBotao(7) = 7
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Forms + AspTip
    SQL = SQL + " AND" + Chr(13)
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
        MsgBox Ms, vbCritical, "URGENTE !!!"
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM MnuBotao WHERE Programa= " + AspTip + Forms + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        For A = 1 To Val(Botoes)
            SQL = " INSERT INTO MnuBotao(" + Chr(13)
            SQL = SQL + " Programa ," + Chr(13)
            SQL = SQL + " Botao ," + Chr(13)
            SQL = SQL + " Nome )" + Chr(13)
            SQL = SQL + " VALUES(" + Chr(13)
            SQL = SQL + AspTip + Forms + AspTip + "," + Chr(13)
            MascTip = "##": MascCpo = A: Mascara
            SQL = SQL + MSqlStr(MascRet) + "," + Chr(13)
            SQL = SQL + MSqlStr(Botao(A)) + ") "
            AbreTabela.SqlSELECT (SQL)
        Next A
        SQL = "UPDATE MnuVinculo SET" + Chr(13)
        SQL = SQL + " BotaoAcesso = " + AspTip + Left(String(Val(Botoes), "X") + Space(20), 20) + AspTip
        SQL = SQL + " WHERE" + Chr(13)
        SQL = SQL + " Programa = " + AspTip + Forms + AspTip
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT BotaoAcesso FROM MnuVinculo" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Programa = " + AspTip + Forms + AspTip + Chr(13)
    SQL = SQL + " AND" + Chr(13)
    SQL = SQL + " Usuario = " + MSqlStr(UsuarioOracle) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    For A = 1 To Val(Botoes)
        If Mid(TblCons("BotaoAcesso"), A, 1) <> "X" Then
'            TlbOpcoes.Buttons(PosBotao(A)).Visible = False
            TlbOpcoes.Buttons(PosBotao(A)).Enabled = False
        Else
'            TlbOpcoes.Buttons(PosBotao(A)).Visible = True
            TlbOpcoes.Buttons(PosBotao(A)).Enabled = True
        End If
    Next A
    TlbOpcoes.Buttons(9).Visible = True
    TlbOpcoes.Buttons(9).Enabled = True
    '****************************************************************************************************************************
    Set TblCons = Nothing
    Opcao = ""
    MensStatusBar ""
    CmdAtualizar.Visible = False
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
    TxtEndereco.Enabled = True
    TxtNumero.Enabled = True
    TxtBairro.Enabled = True
    TxtComplemento.Enabled = True
    TxtCep.Enabled = True
    TxtFantasia.Enabled = True
    TxtFone.Enabled = True
    TxtFax.Enabled = True
    TxtCnpj.Enabled = True
    TxtIE.Enabled = True
    TxtCnae.Enabled = True
    TxtIMunicipal.Enabled = True
    TxtTipo.Enabled = True
    TxtEMail.Enabled = True
    TxtIcmsFormacaoFinalizado.Enabled = True
    TxtRecuperaIcmsMesAnterior.Enabled = True
    TxtInclusaoManual.Enabled = True
End Sub
Private Sub Desativa_Campos()
    TxtCodigo.Enabled = False
    TxtNome.Enabled = False
    TxtEndereco.Enabled = False
    TxtNumero.Enabled = False
    TxtBairro.Enabled = False
    TxtComplemento.Enabled = False
    TxtCep.Enabled = False
    TxtFantasia.Enabled = False
    TxtFone.Enabled = False
    TxtFax.Enabled = False
    TxtCnpj.Enabled = False
    TxtIE.Enabled = False
    TxtCnae.Enabled = False
    TxtIMunicipal.Enabled = False
    TxtTipo.Enabled = False
    TxtEMail.Enabled = False
    TxtIcmsFormacaoFinalizado.Enabled = False
    TxtRecuperaIcmsMesAnterior.Enabled = False
    TxtInclusaoManual.Enabled = False
    Limpa_Campos
End Sub
Private Sub Ler_Tabela()
    On Error Resume Next
    Limpa_Campos
    '----------------------------------------------------------------------------------------------------------------
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + AspTip + TblCadEmpresa("Codigo") + AspTip
    Set TblCadEmpresaAux = AbreTabela.SqlSELECT(SQL)
    '----------------------------------------------------------------------------------------------------------------
    SQL = " SELECT * FROM CafCadEmpresa WHERE Codigo = " + AspTip + TblCadEmpresa("Codigo") + AspTip
    Set TblCafCadEmpresaAux = AbreTabela.SqlSELECT(SQL)
    '----------------------------------------------------------------------------------------------------------------
    If Not (IsNull(TblCadEmpresaAux("Codigo"))) Then TxtCodigo = TblCadEmpresaAux("Codigo") Else TxtCodigo = ""
    If Not (IsNull(TblCadEmpresaAux("Nome"))) Then TxtNome = TblCadEmpresaAux("Nome") Else TxtNome = ""
    If Not (IsNull(TblCadEmpresaAux("Endereco"))) Then TxtEndereco = TblCadEmpresaAux("Endereco") Else TxtEndereco = ""
    If Not (IsNull(TblCadEmpresaAux("Numero"))) Then TxtNumero = TblCadEmpresaAux("Numero") Else TxtNumero = ""
    If Not (IsNull(TblCadEmpresaAux("Bairro"))) Then TxtBairro = TblCadEmpresaAux("Bairro") Else TxtBairro = ""
    If Not (IsNull(TblCadEmpresaAux("Complemento"))) Then TxtComplemento = TblCadEmpresaAux("Complemento") Else TxtComplemento = ""
    If Not (IsNull(TblCadEmpresaAux("Cep"))) Then TxtCep = TblCadEmpresaAux("Cep") Else TxtCep = ""
    If Not (IsNull(TblCadEmpresaAux("Fantasia"))) Then TxtFantasia = TblCadEmpresaAux("Fantasia") Else TxtFantasia = ""
    If Not (IsNull(TblCadEmpresaAux("Fone"))) Then TxtFone = TblCadEmpresaAux("Fone") Else TxtFone = ""
    If Not (IsNull(TblCadEmpresaAux("Fax"))) Then TxtFax = TblCadEmpresaAux("Fax") Else TxtFax = ""
    If Not (IsNull(TblCadEmpresaAux("Cnpj"))) Then TxtCnpj = TblCadEmpresaAux("Cnpj") Else TxtCnpj = ""
    If Not (IsNull(TblCadEmpresaAux("IE"))) Then TxtIE = TblCadEmpresaAux("IE") Else TxtIE = ""
    If Not (IsNull(TblCadEmpresaAux("Cnae"))) Then TxtCnae = TblCadEmpresaAux("Cnae") Else TxtCnae = ""
    If Not (IsNull(TblCadEmpresaAux("IMunicipal"))) Then TxtIMunicipal = TblCadEmpresaAux("IMunicipal") Else TxtIMunicipal = ""
    If Not (IsNull(TblCadEmpresaAux("Tipo"))) Then TxtTipo = TblCadEmpresaAux("Tipo") Else TxtTipo = ""
    If Not (IsNull(TblCadEmpresaAux("Email"))) Then TxtEMail = TblCadEmpresaAux("Email") Else TxtEMail = ""
    '----------------------------------------------------------------------------------------------------------------
    If Not (IsNull(TblCafCadEmpresaAux("IcmsFormacaoFinalizado"))) Then TxtIcmsFormacaoFinalizado = TblCafCadEmpresaAux("IcmsFormacaoFinalizado") Else TxtIcmsFormacaoFinalizado = ""
    If Not (IsNull(TblCafCadEmpresaAux("RecuperaIcmsMesAnterior"))) Then TxtRecuperaIcmsMesAnterior = TblCafCadEmpresaAux("RecuperaIcmsMesAnterior") Else TxtRecuperaIcmsMesAnterior = ""
    If Not (IsNull(TblCafCadEmpresaAux("InclusaoManual"))) Then TxtInclusaoManual = TblCafCadEmpresaAux("InclusaoManual") Else TxtInclusaoManual = ""
    '----------------------------------------------------------------------------------------------------------------
    Codigo = TxtCodigo
    DescricaoCep
    Set TblCadEmpresaAux = Nothing
End Sub
Private Sub Gravar_Tabela()
    Screen.MousePointer = vbHourglass
    If Opcao = "A" Or Opcao = "C" Then
        SQL = "UPDATE CafCadEmpresa SET " + Chr(13)
        SQL = SQL + " IcmsFormacaoFinalizado = " + MSqlStr(TxtIcmsFormacaoFinalizado) + "," + Chr(13)
        SQL = SQL + " RecuperaIcmsMesAnterior = " + MSqlStr(TxtRecuperaIcmsMesAnterior) + "," + Chr(13)
        SQL = SQL + " InclusaoManual = " + MSqlStr(TxtInclusaoManual) + Chr(13)
        SQL = SQL + " WHERE Codigo = " + MSqlStr(Codigo)
        AbreTabela.SqlSELECT (SQL)
    End If
    Screen.MousePointer = 0
End Sub
Private Sub Limpa_Campos()
    TabNavegacao.Tab = 0
    FraVinculo.Visible = False
    LblCepDescricao = ""
    TxtCodigo = ""
    TxtNome = ""
    TxtEndereco = ""
    TxtNumero = ""
    TxtBairro = ""
    TxtComplemento = " "
    TxtCep = ""
    TxtFantasia = ""
    TxtFone = ""
    TxtFax = ""
    TxtCnpj = ""
    TxtIE = ""
    TxtCnae = ""
    TxtIMunicipal = ""
    TxtTipo = ""
    TxtEMail = " "
    TxtIcmsFormacaoFinalizado = " "
    TxtRecuperaIcmsMesAnterior = " "
    TxtInclusaoManual = " "
    FocoPoint = False
    TxtCodigo.BackColor = &H80000005
End Sub
Private Sub Botao_Gravar()
    If TxtCodigo = "" Then TxtCodigo.SetFocus: Exit Sub
    If TxtNome = "" Then TxtNome.SetFocus: Exit Sub
    If TxtEndereco = "" Then TxtEndereco.SetFocus: Exit Sub
    If TxtNumero = "" Then TxtNumero.SetFocus: Exit Sub
    If TxtBairro = "" Then TxtBairro.SetFocus: Exit Sub
    If TxtComplemento = "" Then TxtComplemento.SetFocus: Exit Sub
    If TxtCep = "" Then TxtCep.SetFocus: Exit Sub
    If TxtFantasia = "" Then TxtFantasia.SetFocus: Exit Sub
    If TxtFone = "" Then TxtFone.SetFocus: Exit Sub
    If TxtFax = "" Then TxtFax.SetFocus: Exit Sub
    If TxtCnpj = "" Then TxtCnpj.SetFocus: Exit Sub
    If TxtIE = "" Then TxtIE.SetFocus: Exit Sub
    If TxtCnae = "" Then TxtCnae.SetFocus: Exit Sub
    If TxtIMunicipal = "" Then TxtIMunicipal.SetFocus: Exit Sub
    If TxtTipo = "" Then TxtTipo.SetFocus: Exit Sub
    If TxtEMail = "" Then TxtEMail.SetFocus: Exit Sub
    If Opcao <> "C" Then
        Gravar.Enabled = True
        Gravar.SetFocus
    End If
End Sub
Private Sub CmdCancel_Click()
    Ativa_Botao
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
        SQL = " SELECT Count(*) FROM CadEmpresa"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Navega.Max = TblCons(0)
        SQL = " SELECT Codigo FROM CadEmpresa ORDER BY Codigo"
        Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
        TblCadEmpresa.MoveFirst
        Screen.MousePointer = 0
        Navega.SelStart = 1
        Ler_Tabela
        Proximo.SetFocus
    End If
    If Button.Key = "CmdListar" Then
        Screen.MousePointer = vbHourglass
        If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
        Imprimir.ReportFileName = CaminhoRelatorio + "CadEmpresa.Rpt"
        If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
        Imprimir.WindowTitle = "Relatório de Cadastro de Empresa"
        Imprimir.Action = 1
        Screen.MousePointer = 0
    End If
    If Button.Key = "CmdGrid" Then
        FrmGridCadEmpresa.Show
    End If
    If Button.Key = "CmdSair" Then
        Unload Me
    End If
End Sub
Private Sub CmdAtualizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    FocoPoint = True
End Sub
Private Sub CmdAtualizar_Click()
    Msg = MsgBox("Deseja validar suas alterações feitas nesta consulta ???", vbQuestion + vbYesNo, "Atenção !!!")
    If Msg = vbYes Then
        If Codigo <> TxtCodigo Then
            SQL = " SELECT Codigo FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
            Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
            If Not (TblCadEmpresa.EOF) Then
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
    TblCadEmpresa.MoveFirst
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
    If TblCadEmpresa.BOF Then Exit Sub
    TblCadEmpresa.MovePrevious
    If TblCadEmpresa.BOF Then Exit Sub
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
    If TblCadEmpresa.EOF Then Exit Sub
    TblCadEmpresa.MoveNext
    If TblCadEmpresa.EOF Then Exit Sub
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
    TblCadEmpresa.MoveLast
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
    TblCadEmpresa.MoveFirst
    TblCadEmpresa.Move CLng(Navega.SelStart) - 1
    Ler_Tabela
End Sub
Private Sub OptCodigo_Click()
    Screen.MousePointer = vbHourglass
    SQL = " SELECT Codigo FROM CadEmpresa ORDER BY Codigo"
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    TblCadEmpresa.MoveFirst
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
    SQL = " SELECT Codigo FROM CadEmpresa ORDER BY Nome"
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    TblCadEmpresa.MoveFirst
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
    If Opcao = "I" Then
        SQL = " SELECT Max(CadEmpresa.Codigo) AS Codigo FROM CadEmpresa"
        Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblCadEmpresa("Codigo")) Then
            TxtCodigo = "1"
        Else
            TxtCodigo = CStr(Val(TblCadEmpresa("Codigo")) + 1)
        End If
        MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    End If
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
        FrmGridCadEmpresa.Show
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCodigo_LostFocus()
    TxtCodigo.BackColor = &H80000005
    MensStatusBar ""
    If TxtCodigo = "" Then Exit Sub
    MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
    If Opcao = "C" Then
        Exit Sub
    End If
    If FocoPoint = True Then Exit Sub
    If TxtCodigo = "" Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    SQL = " SELECT Codigo FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadEmpresa.EOF) Then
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNome_LostFocus()
    TxtNome.BackColor = &H80000005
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtCep_LostFocus()
    TxtCep.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCep) <> 0 Then
        MascTip = "########": MascCpo = TxtCep: Mascara: TxtCep = MascRet
    End If
    DescricaoCep
End Sub
Private Sub DescricaoCep()
    CepPadrao = TxtCep: VerCepPadrao
    On Error Resume Next
    SQL = " SELECT * FROM Cep WHERE Codigo = " + AspTip + TxtCep + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCepDescricao.Caption = Trim(TblCons("Nome")) + "/" + TblCons("Uf")
        If TxtEndereco = "" Then TxtEndereco = TblCons("Endereco")
        If TxtBairro = "" Then TxtBairro = TblCons("Bairro")
    Else
        LblCepDescricao.Caption = ""
        If Opcao <> "C" Then
            If TxtCep <> "" Then
                MsgBox "CEP Não Cadastrado", vbExclamation, "Atenção!!!"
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEndereco_LostFocus()
    TxtEndereco.BackColor = &H80000005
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtBairro_LostFocus()
    TxtBairro.BackColor = &H80000005
End Sub
Private Sub TxtComplemento_GotFocus()
    TxtComplemento.SelStart = 0
    TxtComplemento.SelLength = Len(TxtComplemento)
    TxtComplemento.BackColor = &H80000016
End Sub
Private Sub TxtComplemento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtComplemento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtComplemento_LostFocus()
    TxtComplemento.BackColor = &H80000005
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
End Sub
Private Sub TxtFantasia_GotFocus()
    TxtFantasia.SelStart = 0
    TxtFantasia.SelLength = Len(TxtFantasia)
    TxtFantasia.BackColor = &H80000016
End Sub
Private Sub TxtFantasia_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFantasia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFantasia_LostFocus()
    TxtFantasia.BackColor = &H80000005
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFone_LostFocus()
    TxtFone.BackColor = &H80000005
End Sub
Private Sub TxtFax_GotFocus()
    TxtFax.SelStart = 0
    TxtFax.SelLength = Len(TxtFax)
    TxtFax.BackColor = &H80000016
End Sub
Private Sub TxtFax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtFax_LostFocus()
    TxtFax.BackColor = &H80000005
End Sub
Private Sub TxtCnpj_GotFocus()
    If TxtCodigo = "" Then Exit Sub
    TxtCnpj.SelStart = 0
    TxtCnpj.SelLength = Len(TxtCnpj)
    TxtCnpj.BackColor = &H80000016
End Sub
Private Sub TxtCnpj_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCnpj_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCnpj_LostFocus()
    If TxtCodigo = "" Then Exit Sub
    TxtCnpj.BackColor = &H80000005
    Cnpj = ""
    For A = 1 To Len(TxtCnpj)
        If Mid(TxtCnpj, A, 1) >= "0" And Mid(TxtCnpj, A, 1) <= "9" Then
            Cnpj = Cnpj + Mid(TxtCnpj, A, 1)
        End If
    Next A
    Cnpj = Right(String(14, "0") + Cnpj, 14)
    TxtCnpj = Mid(Cnpj, 1, 2) + "." + Mid(Cnpj, 3, 3) + "." + Mid(Cnpj, 6, 3) + "/" + Mid(Cnpj, 9, 4) + "-" + Mid(Cnpj, 13, 2)
    GetCgcCpf = TxtCnpj
    MsgInvCgcCpf = True
    ValidarCgcCpf
    If InvCgcCpf = True Then
        TxtCnpj.SetFocus
        Exit Sub
    End If
End Sub
Private Sub TxtIe_GotFocus()
    TxtIE.SelStart = 0
    TxtIE.SelLength = Len(TxtIE)
    TxtIE.BackColor = &H80000016
End Sub
Private Sub TxtIe_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIe_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtIe_LostFocus()
    TxtIE.BackColor = &H80000005
End Sub
Private Sub TxtCnae_GotFocus()
    TxtCnae.SelStart = 0
    TxtCnae.SelLength = Len(TxtCnae)
    TxtCnae.BackColor = &H80000016
End Sub
Private Sub TxtCnae_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCnae_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtCnae_LostFocus()
    TxtCnae.BackColor = &H80000005
    If TxtCnae <> "" Then
       MascTip = "#######": MascCpo = TxtCnae: Mascara: TxtCnae = MascRet
    End If
End Sub
Private Sub TxtIMunicipal_GotFocus()
    TxtIMunicipal.SelStart = 0
    TxtIMunicipal.SelLength = Len(TxtIMunicipal)
    TxtIMunicipal.BackColor = &H80000016
End Sub
Private Sub TxtIMunicipal_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIMunicipal_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtIMunicipal_LostFocus()
    TxtIMunicipal.BackColor = &H80000005
    If TxtCnae <> "" Then
       MascTip = "############": MascCpo = TxtIMunicipal: Mascara: TxtIMunicipal = MascRet
    End If
End Sub
Private Sub TxtTipo_GotFocus()
    TxtTipo.SelStart = 0
    TxtTipo.SelLength = Len(TxtTipo)
    TxtTipo.BackColor = &H80000016
End Sub
Private Sub TxtTipo_KeyDown(KeyCode As Integer, Shift As Integer)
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
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}"
    If KeyAscii = Asc("'") Then KeyAscii = 0
    If Not (KeyAscii = Asc("C") Or KeyAscii = Asc("I") Or KeyAscii = Asc("V") Or KeyAscii = Asc("T")) Then KeyAscii = 0
End Sub
Private Sub TxtTipo_LostFocus()
    TxtTipo.BackColor = &H80000005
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
    KeyAscii = Asc(LCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Botao_Gravar
    If KeyAscii = Asc("'") Then KeyAscii = 0
End Sub
Private Sub TxtEmail_LostFocus()
    TxtEMail.BackColor = &H80000005
End Sub
Private Sub TxtIcmsFormacaoFinalizado_GotFocus()
    TxtIcmsFormacaoFinalizado.SelStart = 0
    TxtIcmsFormacaoFinalizado.SelLength = Len(TxtIcmsFormacaoFinalizado)
    TxtIcmsFormacaoFinalizado.BackColor = &H80000016
End Sub
Private Sub TxtIcmsFormacaoFinalizado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIcmsFormacaoFinalizado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtIcmsFormacaoFinalizado_DblClick: KeyAscii = 0
End Sub
Private Sub TxtIcmsFormacaoFinalizado_LostFocus()
    TxtIcmsFormacaoFinalizado.BackColor = &H80000005
End Sub
Private Sub TxtIcmsFormacaoFinalizado_DblClick()
    If Trim(TxtIcmsFormacaoFinalizado) = "" Then TxtIcmsFormacaoFinalizado = "X": SendKeys "{TAB}": Exit Sub
    If TxtIcmsFormacaoFinalizado = "X" Then TxtIcmsFormacaoFinalizado = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtRecuperaIcmsMesAnterior_GotFocus()
    TxtRecuperaIcmsMesAnterior.SelStart = 0
    TxtRecuperaIcmsMesAnterior.SelLength = Len(TxtRecuperaIcmsMesAnterior)
    TxtRecuperaIcmsMesAnterior.BackColor = &H80000016
End Sub
Private Sub TxtRecuperaIcmsMesAnterior_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRecuperaIcmsMesAnterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtRecuperaIcmsMesAnterior_DblClick: KeyAscii = 0
End Sub
Private Sub TxtRecuperaIcmsMesAnterior_LostFocus()
    TxtRecuperaIcmsMesAnterior.BackColor = &H80000005
End Sub
Private Sub TxtRecuperaIcmsMesAnterior_DblClick()
    If Trim(TxtRecuperaIcmsMesAnterior) = "" Then TxtRecuperaIcmsMesAnterior = "X": SendKeys "{TAB}": Exit Sub
    If TxtRecuperaIcmsMesAnterior = "X" Then TxtRecuperaIcmsMesAnterior = "": SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtInclusaoManual_GotFocus()
    TxtInclusaoManual.SelStart = 0
    TxtInclusaoManual.SelLength = Len(TxtInclusaoManual)
    TxtInclusaoManual.BackColor = &H80000016
End Sub
Private Sub TxtInclusaoManual_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInclusaoManual_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Limpa_Campos
        Ativa_Botao
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii <> 0 Then TxtInclusaoManual_DblClick: KeyAscii = 0
End Sub
Private Sub TxtInclusaoManual_LostFocus()
    TxtInclusaoManual.BackColor = &H80000005
End Sub
Private Sub TxtInclusaoManual_DblClick()
    If Trim(TxtInclusaoManual) = "" Then TxtInclusaoManual = "X": SendKeys "{TAB}": Exit Sub
    If TxtInclusaoManual = "X" Then TxtInclusaoManual = "": SendKeys "{TAB}": Exit Sub
End Sub

Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
End Sub
